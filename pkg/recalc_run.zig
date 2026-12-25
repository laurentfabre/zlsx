//! §5.7's recalc pipeline, from a model build to a committed file, and
//! the two entry points a caller actually has (M5d2).
//!
//! What this file is
//! -----------------
//! Every stage of §5.7 existed before this row and none of them were
//! wired to each other. `WorkbookEnv.build` models a workbook,
//! `graph.build`/`iterate.run` evaluate one, `resolved.project`/`patch`
//! turn values into bytes, `recalc_txn.prepare` stages those bytes into
//! one candidate, and `PartStore.saveCommitted` publishes a candidate
//! atomically. This is the function that calls them in order, plus the
//! three gates §5.7 puts between them.
//!
//! Why the ordering in `saveWithRecalc` is not a style choice
//! ----------------------------------------------------------
//! §5.7.9 makes it normative: prepare fully → serialize the output bytes
//! **from the prepared, unswapped state** → write temp → `File.sync` →
//! final cancellation poll → rename → swap → directory fsync. Each
//! adjacency is load bearing.
//!
//!   * Serializing from the *unswapped* candidate is what lets a rename
//!     failure leave memory untouched. If the swap came first there
//!     would be no un-swapped state left to fall back to, and a failed
//!     save would have mutated the workbook it failed to write.
//!   * The last poll sits immediately before the rename, so a
//!     cancellation can never commit a file. Everything after it —
//!     rename, swap, dir fsync — is non-cancellable, and the swap is
//!     `Candidate.swap`, which cannot fail. `PartStore.CommitHook`
//!     enforces that by taking a `void`-returning function.
//!   * The directory fsync comes *after* the swap because it is allowed
//!     to fail and the swap is not. A failure there is a
//!     `durability_warning` on a successful save — the rename already
//!     committed, so reporting an error would contradict the state on
//!     disk.
//!
//! `recalculate()` is the same pipeline with the file half removed: it
//! swaps as the final pipeline operation and never opens anything.
//!
//! The three gates
//! ---------------
//!   * **Logical-view gate.** §5.7.1 builds the model over the logical
//!     view — stored cells plus staged deltas plus appends. Deltas are
//!     modeled; appends and fresh-emit bodies are not cells the source
//!     part has, and §5.8b's approved mutation set cannot insert one.
//!     So a workbook carrying either refuses *before* the model is
//!     built rather than recalculating a view that silently omits them.
//!   * **Pre-M7 gate.** `resolved.patch`'s: a non-1×1 result, a
//!     dynamic-array anchor or a legacy CSE array is
//!     `FormulaSpillPersistUnsupported`. It runs over the whole
//!     projection before a byte is written, so a refusal has produced
//!     nothing to roll back — and it runs before `prepare`, so the
//!     workbook has no candidate either.
//!   * **Embedding staleness preflight** (§5.7.1 step 3b). After
//!     staging, before the candidate: a staged cell whose bytes changed
//!     and which lands inside any coverage refuses with
//!     `FormulaStaleEmbeddings`. v1 has nowhere to record "this vector
//!     is stale" — `zlsxER1` has no status field and `hashes.bin` no
//!     sentinel — so the alternative to refusing is committing changed
//!     values under hashes that no longer describe them.
//!
//! The no-formula rule
//! -------------------
//! A workbook with no formula cells at all is left byte-identical, calc
//! state included. §5.7.6's truthful producer state says what zlsx's
//! caches are worth, and a run that computed nothing produced none;
//! writing `fullCalcOnLoad="1"` there would ask a consumer to
//! recalculate a workbook with nothing to calculate, and would make a
//! recalc-on-save of a formula-free file differ from a plain save. The
//! identity is a test, not a remark.

const std = @import("std");
const assert = std.debug.assert;
const Allocator = std.mem.Allocator;

const control = @import("zlsx_control");
const coords = @import("zlsx_refs");
const engine = @import("zlsx_formula");
const zlsx = @import("zlsx");

const embedding_part = @import("embedding_part.zig");
const pivots_mod = @import("pivots.zig");
const recalc_txn = @import("recalc_txn.zig");
const store_mod = @import("store.zig");
const workbook_mod = @import("workbook.zig");
/// §9.1 M10q's fill probe, re-exported so the bench harness can install
/// tallies without reaching through a private import.
pub const fill_probe = workbook_mod.fill_probe;

const Workbook = workbook_mod.Workbook;
const Worksheet = workbook_mod.Worksheet;
const WorkbookEnv = workbook_mod.WorkbookEnv;
const Error = workbook_mod.Error;

pub const Control = control.Control;
pub const Report = recalc_txn.Report;
pub const RunInputs = engine.run_inputs.RunInputs;
/// §5.8c's authoring dialect (M7c, Zig-only until M9a2). Lives at the
/// projection seam — the same layer setCell publications ride — and is
/// re-exported here so a caller can spell it without importing the
/// engine tree.
pub const FormulaWrite = engine.resolved.FormulaWrite;

/// §5.4b's comparator with the shipped fold wired in.
///
/// `value.Collation` takes its fold as a parameter so the *semantics*
/// stay independent of the build graph, but a recalc entry point has to
/// supply one, and there is exactly one right answer: the fold in the
/// `zlsx` module's `unicode/` tree, which this layer already imports.
/// A caller may still override it; the default is not a placeholder.
pub const collation_v1: engine.value.Collation = .{ .fold = &foldString };

fn foldString(allocator: Allocator, s: []const u8) anyerror![]u8 {
    return zlsx.casefold.foldString(allocator, s);
}

/// M9a1: the rule versions `zlsx_engine_fingerprint()` names, read from
/// the engine so the exported identity cannot drift from the code that
/// implements each rule. The C ABI cannot import the engine directly —
/// this seam is the one place it already reaches recalc semantics.
pub const rule_versions = .{
    .excel_fp = engine.value.excel_fp_rules_v1.name,
    .rng = engine.rng.version,
    .collation = collation_v1.version,
};

/// M9a1: §5.3a's publish seam, re-exported for the C ABI. Blank never
/// crosses a public boundary; this is the one mandatory conversion.
pub const publish = engine.value.publish;
pub const PublishedScalar = engine.value.PublishedScalar;

/// Everything about a recalc that is not a `RunInputs`.
///
/// The split follows §5.5: `RunInputs` is what makes a run reproducible
/// — clock, seed, fidelity, resource limits, and the cancel/deadline
/// pair that is deliberately outside the fingerprint. This struct is the
/// policy around it.
pub const Options = struct {
    /// §5.4b, injected. See `collation_v1`.
    collation: engine.value.Collation = collation_v1,
    /// §9's bound on *modeling the workbook*.
    limits: engine.decode.Limits = .{},
    /// §9's bound on the *shape of a formula*.
    parse_limits: engine.parser.Limits = .{},
    /// §9's bound on *work done*, including §5.6c's two iteration
    /// ceilings.
    work_limits: engine.iterate.WorkLimits = .{},
    /// §5.7.7's policy for constructs this engine does not implement.
    on_unsupported: recalc_txn.OnUnsupported = .refuse,
    /// §5.7.4's counted retention.
    max_retained_generations: usize = recalc_txn.default_max_retained_generations,
    max_retained_bytes: u64 = recalc_txn.default_max_retained_bytes,
    /// M9a2's refusal seam (decision M9a1-4): when non-null, a Plane-2
    /// refusal is MOVED here — census included — before the error
    /// returns, and the caller owns it (`Refusal.deinit` with the
    /// workbook's allocator, which is what allocated it). Untouched on
    /// success, cancellation and non-refusal errors. Null keeps the
    /// pre-M9a2 behaviour: the census dies with the refusal and only
    /// the error name crosses.
    refusal_out: ?*recalc_txn.Refusal = null,
};

// ─── the entry points (§12.1) ────────────────────────────────────

/// §5.7's in-memory transaction: prepare, then swap as the final
/// pipeline operation. No file is involved and none is opened.
///
/// On any refusal or cancellation the workbook is exactly as it was —
/// the candidate is abandoned before this returns, and every gate above
/// it runs before a candidate exists at all.
pub fn recalculate(
    wb: *Workbook,
    gpa: Allocator,
    io: std.Io,
    run: RunInputs,
    opts: Options,
) Error!Report {
    var prepared = try prepare(wb, gpa, io, run, opts);
    switch (prepared) {
        .none => |r| return r,
        .refused => |r| return takeRefusal(wb, opts, r),
        .ok => |*candidate| {
            candidate.swap(wb);
            return candidate.takeReport();
        },
    }
}

/// The `.refused` arm's single exit: name the error, then either move
/// the refusal — census and all — into the caller's `refusal_out` slot
/// or free it. Returning the error *value* keeps both callers a
/// one-liner.
fn takeRefusal(wb: *Workbook, opts: Options, refusal: recalc_txn.Refusal) workbook_mod.Error {
    var r = refusal;
    const e = r.toWorkbookError();
    if (opts.refusal_out) |slot| slot.* = r else r.deinit(wb.allocator);
    return e;
}

/// §5.7.9's file transaction, in the order §5.7.9 makes normative.
/// The candidate carries the save plans (the fold): every sheet's cell
/// deltas and cell styles, the styles plan, the defined names.
///
/// The bytes written are serialized from the prepared candidate, not
/// from the workbook: the swap has not happened yet and must not, so
/// that any failure before the rename leaves both the destination's
/// prior bytes and the workbook's memory untouched. The swap runs inside
/// the commit region, between the rename and the directory fsync.
pub fn saveWithRecalc(
    wb: *Workbook,
    gpa: Allocator,
    io: std.Io,
    path: []const u8,
    run: RunInputs,
    opts: Options,
) Error!Report {
    // A torn model must not ship through ANY save: judged first on
    // every arm, its remedy — discard the instance — ahead of every
    // other verdict (Codex #208 r5 REL-501; in-house RTG r1 REL-103).
    try wb.requireCompleteStructuralState();
    // The run's own verdicts first — a bad input or a token already up
    // is what `prepare` would answer (in-house RTG r2 B-REL-205).
    try validateRun(run);
    var watch: control.Watch = .init(io, controlOf(run));
    watch.poller().check() catch return Error.Cancelled;
    // Both arms carry the workbook's staged save plans — every
    // `setCell`, every staged defined name, the shared strings and
    // pivot markers they imply — so the file this transaction commits
    // is the plain save plus the recalc (the save-plan fold,
    // 2026-09-11; until it, either arm's file lacked them while memory
    // kept them, and the transaction refused them — in-house RTG r1
    // B-REL-101, r2 A/B-REL-201). The candidate arm renders them over
    // the candidate inside `recalc_txn.prepare` and drains them at the
    // swap, so a failure before the rename leaves them staged; the arm
    // with nothing to recalculate IS the plain save, `applySavePlans`
    // over the live store included. Appended rows are the one staged
    // state that stays refused (`logicalViewGate`): the model cannot
    // read them.
    var prepared = try prepareWith(wb, gpa, io, run, opts, true);
    switch (prepared) {
        .refused => |r| return takeRefusal(wb, opts, r),
        // Nothing to recalculate, so nothing to prepare — the plain
        // save of the live store, plans applied to it first as `save`
        // applies them (an install, as a save's is), which is what
        // "byte-identical to a plain save" means here.
        .none => |r| {
            try wb.applySavePlans();
            const commit = try wb.store.saveControlled(io, path, watch.poller());
            var out = r;
            if (commit.durability_warning) out.durability.warn(commit.durability_errno);
            return out;
        },
        .ok => |*candidate| {
            var swapper: Swapper = .{ .wb = wb, .candidate = candidate };

            const commit = candidate.next.saveCommitted(
                io,
                path,
                watch.poller(),
                swapper.hook(),
            ) catch |err| {
                // Pre-commit, by construction: `saveCommitted` cannot
                // return an error after `finish`, and `finish` is the
                // rename. So the candidate is still un-swapped and the
                // destination still holds whatever it held before.
                assert(!swapper.fired);
                candidate.abandon();
                return err;
            };
            assert(swapper.fired);

            var out = candidate.takeReport();
            // §5.7.9's dormant slot, and the one mutation permitted
            // after the swap: two scalar stores into memory the report
            // already owned before the transaction began.
            if (commit.durability_warning) out.durability.warn(commit.durability_errno);
            return out;
        },
    }
}

/// The swap, as something `PartStore` can call without knowing what a
/// candidate is.
///
/// `fired` is not bookkeeping for its own sake: it is how the two
/// assertions above state §5.7.9's rule — an error implies the hook did
/// not run, and a success implies it did — in a form a Debug build
/// enforces rather than a comment a reader has to trust.
const Swapper = struct {
    wb: *Workbook,
    candidate: *recalc_txn.Candidate,
    fired: bool = false,

    fn hook(self: *Swapper) store_mod.CommitHook {
        return .{ .ctx = self, .call = call };
    }

    fn call(ctx: ?*anyopaque) void {
        const self: *Swapper = @ptrCast(@alignCast(ctx.?));
        self.candidate.swap(self.wb);
        self.fired = true;
    }
};

/// §5.10's control, as `RunInputs` carries it. Both fields are outside
/// `EffectiveRunInputs` by construction, so threading them here cannot
/// change what a run fingerprints as.
fn controlOf(run: RunInputs) Control {
    return .{ .cancel = run.cancel, .deadline = run.deadline };
}

// ─── prepare ─────────────────────────────────────────────────────

/// What `prepare` produced. Three arms rather than `recalc_txn.Result`'s
/// two: a workbook with no formulas has no candidate *and* no refusal,
/// and collapsing that into either would make a no-op either a mutation
/// or an error.
pub const Prepared = union(enum) {
    ok: recalc_txn.Candidate,
    refused: recalc_txn.Refusal,
    /// Nothing to recalculate. The report is complete and empty.
    none: Report,
};

/// Run §5.7 steps 1–4 and hand back the candidate, un-swapped.
///
/// Public because M5d3's `writerSaveWithRecalc` composes the same
/// candidate across a different serialization, and because a caller that
/// wants to inspect a recalc before committing it has nowhere else to
/// stand.
///
/// **The `.ok` arm is an obligation**: exactly one of `swap` or
/// `abandon` must be called on the candidate. Neither leaks a whole
/// generation; both is a safety-checked assertion.
pub fn prepare(
    wb: *Workbook,
    gpa: Allocator,
    io: std.Io,
    run: RunInputs,
    opts: Options,
) Error!Prepared {
    return prepareWith(wb, gpa, io, run, opts, false);
}

/// `prepare`, with the save-plan fold decided by the caller: the file
/// transaction folds (`saveWithRecalc`), the in-memory ones and the
/// exported `prepare` do not — a candidate a caller inspects before
/// committing carries the run alone, as it always has.
fn prepareWith(
    wb: *Workbook,
    gpa: Allocator,
    io: std.Io,
    run: RunInputs,
    opts: Options,
    fold_save_plans: bool,
) Error!Prepared {
    try validateRun(run);
    // A torn instance's remedy is to discard it; every arm says so —
    // the `.none` arm included, which returns before any predicate
    // that would have said it (in-house RTG r3 B-REL-304).
    try wb.requireCompleteStructuralState();

    var watch: control.Watch = .init(io, controlOf(run));
    watch.poller().check() catch return Error.Cancelled;

    // Gate one, before the model: the logical view has to be one this
    // pipeline can both read and write back.
    try logicalViewGate(wb);

    var model = switch (try WorkbookEnv.build(gpa, wb, .{
        .collation = opts.collation,
        .fidelity = run.fidelity,
        .limits = opts.limits,
    })) {
        .ok => |m| m,
        .refused => |r| return censusRefusal(wb, run, opts, r.planeTwo(), null, fold_save_plans),
    };
    defer model.deinit();
    // §9.1 M10r, and the `defer` above is the whole argument for it: this
    // model is a candidate nobody outside `prepare` can see, so a refused
    // run does not have to be able to undo its publications — it throws
    // the model away instead. That buys the drive the right to overwrite
    // each formula record's value rather than lay a second `Cell` over
    // it, and the engine the right to keep no journal. The two flags are
    // one decision (`publish_in_place`'s header); `retractResult`
    // asserts they were made together.
    model.publish_in_place = true;

    var arena: workbook_mod.fill_probe.Arena = .init(gpa, .run);
    defer arena.deinit();
    const a = arena.allocator();

    // The cell records are the run's big fixed-size record (M10e). They
    // live on the gpa, exact-sized, for exactly `prepare`'s scope — on
    // the run arena they landed at the ladder's high water and bought
    // the next half-again chunk.
    var bridge: workbook_mod.GraphBridge = .{ .model = &model, .gpa = gpa };
    const input = try bridge.buildInput(a, gpa);
    // Freed the moment the drive returns (§9.1 M10i): the records are
    // the engine's input, and holding them through staging kept 10.2 MB
    // resident at the projection instant for nothing. The flag covers
    // the refusal returns in between.
    var input_owned = true;
    defer if (input_owned) gpa.free(input.cells);

    // §5.7's no-formula rule. Decided on the model rather than on the
    // output bytes: "this workbook has nothing to calculate" is a
    // property of the file, and a run that merely happened to change no
    // byte is a different (and much later) statement.
    if (input.cells.len == 0) return .{ .none = .{ .resolved = run.effective(.recalc) } };

    // The recalc-transaction guard, once the run is known to build a
    // candidate: `recalc_txn.prepare` is the authority (in-house r1
    // RTG-DOC-101), this call spends no graph, drive or staging on a
    // swap that cannot happen — and sits AFTER the no-formula decision
    // so the `.none` arm, which builds nothing, stays legal.
    try wb.requireGenerationUnmodified();

    var g = switch (try engine.graph.build(gpa, input, bridge.resolver(), .{
        .parse_limits = opts.parse_limits,
        .limits = opts.work_limits,
    })) {
        .ok => |x| x,
        .refused => |r| return censusRefusal(wb, run, opts, r.planeTwo(), null, fold_save_plans),
    };
    // Owned here only until `engine.iterate.run` below: the engine
    // takes the graph, error paths included, and frees it before
    // building any §5.6e replacement — the two coexisting was the
    // run's memory peak (§9.1). The flag covers the returns between.
    var g_owned = true;
    defer if (g_owned) g.deinit();
    // Read here because the drive takes the graph below, and §9.1d wants
    // the number before it is gone. `build` charges its own local
    // counter set (`graph.build` only shares one when the caller passes
    // it), so the run-level `counters` further down never sees these
    // edges — `stats` is the only place they exist.
    const built_edges = g.stats.edges;

    // Every formula cell is a root. A recalc is the whole workbook by
    // definition (§5.7.1), and stating it as roots rather than as "run
    // the whole graph" is what keeps §5.6e's rebuild honest: a dynamic
    // reference discovered on pass two widens the closure these roots
    // derive, and a frozen component list could not.
    //
    // Stated, not materialized (§9.1 M10m): one `graph.Key` per cell was
    // 3.84 MB alive across the whole drive to hold coordinates
    // `input.cells` already carries, and `plan` mints each key at the
    // moment it probes for it. The rule outlives a rebuild exactly as
    // the array did — both read the same records.
    const roots: engine.graph.Roots = .{ .cells = input.cells };

    var rng: engine.rng.Rng = .init(run.rng_seed);
    var draws = rng.drawSource();
    var schedule: engine.draws.Schedule = .{};
    defer schedule.deinit(gpa);
    draws.schedule = &schedule;
    draws.gpa = gpa;

    const eval_opts: workbook_mod.EvaluateOptions = .{
        .collation = opts.collation,
        .fidelity = run.fidelity,
        .limits = opts.limits,
        .parse_limits = opts.parse_limits,
        .work_limits = opts.work_limits,
        .now_utc_ms = run.now_utc_ms,
        .utc_offset_min = run.utc_offset_min,
        .platform_profile = run.platform_profile,
        // Workbook-derived, never caller-set (§5.4a, §5.4d): the same
        // text is a different serial under each epoch and a different
        // character count under each compatibility version.
        .date_system = model.calc.date_system,
        .text_compat = switch (model.calc.text_compat) {
            .v1 => .cv1,
            .v2 => .cv2,
        },
        .draws = &draws,
    };

    var driver: Driver = .{
        .wb = wb,
        .model = &model,
        .arena = a,
        .scratch = workbook_mod.fill_probe.Arena.init(gpa, .scratch),
        .gpa = gpa,
        .opts = eval_opts,
        .watch = &watch,
    };
    defer driver.deinit();
    // Every evaluable cell lands exactly one `Published` entry, and the
    // count is known here — sized once, the list neither walks the
    // growth ladder (its churn was a §9.1 line) nor holds a last
    // doubling's overshoot at the staging peak.
    try driver.published.ensureTotalCapacityPrecise(gpa, input.cells.len);
    try driver.published_at.ensureTotalCapacity(gpa, @intCast(input.cells.len));

    var counters: engine.graph.WorkCounters = .{ .limits = opts.work_limits };
    {
        // Pre-flight only: the plan's refusal and its charges are what
        // this call is for, and the plan itself is discarded — into its
        // own scratch, not `a`, which would hold the dead plan through
        // the whole drive (§9.1 M10j: 1.26 MB at the drive's peak
        // instant).
        var plan_scratch = std.heap.ArenaAllocator.init(gpa);
        defer plan_scratch.deinit();
        switch (try engine.graph.plan(g, gpa, plan_scratch.allocator(), roots, &counters, .{
            .iterating = model.calc.iterate,
        })) {
            .ok => {},
            .refused => |r| return censusRefusal(wb, run, opts, r.planeTwo(), null, fold_save_plans),
        }
    }

    g_owned = false;
    const outcome = try engine.iterate.run(gpa, g, driver.host(), .{
        .limits = opts.work_limits,
        .settings = .{
            .iterate = model.calc.iterate,
            .iterate_count = model.calc.iterate_count,
            .iterate_delta = model.calc.iterate_delta,
        },
        .schedule = &schedule,
        .counters = &counters,
        .closure = .{ .roots = roots, .iterating = model.calc.iterate },
        .rebuild = .{ .input = input, .resolver = bridge.resolver() },
        .retraction = .candidate_discard,
    });
    if (driver.failure) |e| return e;
    var iter_report = switch (outcome) {
        .ok => |r| r,
        .refused => |r| return censusRefusal(
            wb,
            run,
            opts,
            driver.refused_plane orelse r.planeTwo(),
            driver.refused_at,
            fold_save_plans,
        ),
    };
    // Everything the candidate's report takes from the drive is these
    // three numbers, so they fold here and the per-component records
    // are freed before staging begins — the 72-byte-per-cell list was
    // resident through the staging peak for three scalars (§9.1 M10f).
    const drive_passes = totalPasses(iter_report);
    const drive_non_converged = iter_report.non_converged_cells;
    const drive_dynamic_passes = iter_report.dynamic_passes;
    iter_report.deinit(gpa);
    // The engine read its inputs for the last time inside the drive —
    // the report above retains only its own components (§9.1 M10i).
    input_owned = false;
    gpa.free(input.cells);

    watch.poller().check() catch return Error.Cancelled;

    // §5.7.3 step 3 and §5.7.1 step 3b, in that order: stage the bytes,
    // then ask whether staging them invalidated a coverage.
    //
    // Staging gets its own arena rather than the run's: an arena sizes
    // each new chunk from its previous one, so a staging request landing
    // on the run arena's evaluation-era high water bought chunks an
    // order of magnitude past what staging holds (§9.1's profile:
    // 121.3 MiB of chunk for ~20 MiB of staged data). Same lifetime —
    // the candidate copies everything it keeps (`replacePart`
    // compresses and dupes), so nothing outlives `prepare` either way.
    var stage_arena: workbook_mod.fill_probe.Arena = .init(gpa, .stage);
    defer stage_arena.deinit();
    var staged = try stage(wb, gpa, stage_arena.allocator(), &model, &driver, run, opts);
    switch (staged) {
        .refused => |plane| return censusRefusal(wb, run, opts, plane, null, fold_save_plans),
        .ok => |*s| {
            if (try staleCoverage(wb, s.cells)) {
                return censusRefusal(wb, run, opts, .FormulaStaleEmbeddings, null, fold_save_plans);
            }

            watch.poller().check() catch return Error.Cancelled;

            var result = try recalc_txn.prepare(wb, s.parts, &.{}, .{
                .max_retained_generations = opts.max_retained_generations,
                .max_retained_bytes = opts.max_retained_bytes,
                .on_unsupported = opts.on_unsupported,
                .cancel = run.cancel,
                .resolved = run.effective(.recalc),
                .fold_save_plans = fold_save_plans,
            });
            switch (result) {
                .refused => |r| return .{ .refused = r },
                .ok => |*candidate| {
                    candidate.report.cells_written = s.cells_written;
                    candidate.report.passes = drive_passes;
                    candidate.report.non_converged_cells = drive_non_converged;
                    candidate.report.dynamic_passes = drive_dynamic_passes;
                    candidate.report.dependency_edges = built_edges;
                    return .{ .ok = candidate.* };
                },
            }
        },
    }
}

fn totalPasses(r: engine.iterate.Report) u32 {
    var n: u32 = 0;
    for (r.components) |c| n +|= c.passes;
    return n;
}

/// A plane-2 refusal, routed through §5.7.7's census so the caller's
/// `on_unsupported` policy is the thing that decides.
///
/// Handing it to `recalc_txn.prepare` rather than returning it directly
/// is what makes `.keep_stale_and_mark` mean something: a refusal from
/// an eligible plane becomes a mark-only run there, and one from any
/// other plane refuses whatever the caller asked for. Deciding here
/// would put the eligibility table in two places.
fn censusRefusal(
    wb: *Workbook,
    run: RunInputs,
    opts: Options,
    plane: engine.decode.PlaneTwo,
    at: ?engine.env.CellRef,
    fold_save_plans: bool,
) Error!Prepared {
    const entry: recalc_txn.Unsupported = .{
        .plane = plane,
        .sheet = if (at) |c| c.sheet.toInt() else 0,
        .row = if (at) |c| c.row.oneBased() else 0,
        .col = if (at) |c| c.col.zeroBased() else 0,
    };
    const result = try recalc_txn.prepare(wb, &.{}, &.{entry}, .{
        .max_retained_generations = opts.max_retained_generations,
        .max_retained_bytes = opts.max_retained_bytes,
        .on_unsupported = opts.on_unsupported,
        .cancel = run.cancel,
        .resolved = run.effective(.recalc),
        .fold_save_plans = fold_save_plans,
    });
    return switch (result) {
        .ok => |c| .{ .ok = c },
        .refused => |r| .{ .refused = r },
    };
}

// ─── gate one: the logical view (§5.7.1) ─────────────────────────

/// A recalc reads the logical view and writes back through §5.8b's
/// approved mutation set, and the two do not cover the same ground.
///
/// Staged *deltas* are modeled (`WorkbookEnv.build` inserts them at the
/// staged layer) and land on `<c>` elements the part already has, so
/// they patch. Appended rows and fresh-emit bodies are cells the part
/// does not have; `resolved.patch` refuses to insert one, and a model
/// that quietly omitted them would compute `SUM(A:A)` over a column the
/// caller has already added to. Refusing here — before the model, before
/// any candidate — is the only answer that is both truthful and
/// zero-mutation.
/// `RunInputs.validate`'s two verdicts as the pipeline's errors — the
/// one mapping, read by `prepare` and by `saveWithRecalc`'s entry.
fn validateRun(run: RunInputs) Error!void {
    run.validate() catch |e| return switch (e) {
        error.LimitOutOfRange => Error.FormulaLimitExceeded,
        error.UtcOffsetOutOfRange => Error.FormulaMalformedInput,
    };
}

fn logicalViewGate(wb: *Workbook) Error!void {
    for (wb.worksheets) |*ws| {
        if (ws.appended_rows.items.len > 0 or ws.body.items.len > 0) {
            // Over an installed-into generation the generation's
            // verdict is the complete remedy — "save first" would lead
            // to the same verdict one save later (in-house RTG r2
            // A-REL-202).
            try wb.requireGenerationUnmodified();
            return Error.SheetHasUnsavedAppends;
        }
    }
}

// ─── the evaluation driver (§5.6c/§5.6e host) ────────────────────

/// One published value, kept alongside the model's computed layer.
///
/// The layer holds values because that is what a read needs; this holds
/// the *shape* and the *dialect* as well, because §5.7.3's pre-M7 gate
/// is a statement about those two and both are gone by the time a
/// publication reaches the patcher.
const Published = struct {
    cell: engine.env.CellRef,
    shape: engine.value.Shape,
    /// The value, flattened (§9.1 M10k): a `ScalarValue` field was 32
    /// bytes — two nested union tags and their padding around a payload
    /// that never exceeds a pointer and a length — and with it the
    /// record was 56. One of these is resident per evaluable cell from
    /// the drive's publish instant through staging's last sheet, on
    /// both sides of the era boundary the peak table names.
    word: u64 = 0,
    extra: u32 = 0,
    tag: Tag = .blank,
    /// False between `evaluate` (which is where the shape is knowable)
    /// and `publish` (which is where the value is). A cell the engine
    /// evaluated but chose not to publish must not be staged: the entry
    /// exists to hold its shape, and treating its placeholder as a
    /// result would cache a zero nothing computed.
    has_value: bool = false,

    const Tag = enum(u8) { number, text, boolean, err_known, err_rich, blank };

    fn setValue(self: *Published, v: engine.value.ScalarValue) void {
        switch (v) {
            .number => |x| {
                self.tag = .number;
                self.word = @bitCast(x);
            },
            .text => |t| {
                assert(t.len <= std.math.maxInt(u32));
                self.tag = .text;
                self.word = @intFromPtr(t.ptr);
                self.extra = @intCast(t.len);
            },
            .boolean => |b| {
                self.tag = .boolean;
                self.word = @intFromBool(b);
            },
            .err => |e| switch (e) {
                .known => |k| {
                    self.tag = .err_known;
                    self.word = @backingInt(k);
                },
                .rich => |t| {
                    assert(t.len <= std.math.maxInt(u32));
                    self.tag = .err_rich;
                    self.word = @intFromPtr(t.ptr);
                    self.extra = @intCast(t.len);
                },
            },
            .blank => self.tag = .blank,
        }
    }

    fn value(self: Published) engine.value.ScalarValue {
        return switch (self.tag) {
            .number => .{ .number = @bitCast(self.word) },
            .text => .{ .text = self.bytes() },
            .boolean => .{ .boolean = self.word != 0 },
            .err_known => .{ .err = .{ .known = @fromBackingInt(@intCast(self.word)) } },
            .err_rich => .{ .err = .{ .rich = self.bytes() } },
            .blank => .blank,
        };
    }

    /// A zero-length text keeps no pointer — `@ptrFromInt(0)` is not a
    /// slice base — so the empty case answers with a constant.
    fn bytes(self: Published) []const u8 {
        if (self.extra == 0) return "";
        const p: [*]const u8 = @ptrFromInt(self.word);
        return p[0..self.extra];
    }
};

/// A cell's identity in eight bytes: the format bounds a row to
/// 1 048 576 (< 2²¹) and a column to 16 384 (< 2¹⁴), leaving 29 bits
/// of sheet index — more parts than any archive that opens can hold.
/// The asserts keep the packing honest against either bound moving.
fn cellKey(cell: engine.env.CellRef) u64 {
    const row: u64 = @backingInt(cell.row);
    const col: u64 = @backingInt(cell.col);
    const sheet: u64 = cell.sheet.toInt();
    assert(row < (1 << 21));
    assert(col < (1 << 14));
    assert(sheet < (1 << 29));
    return (sheet << 35) | (row << 14) | col;
}

/// The package's `iterate.Host` for a whole-workbook recalc.
///
/// Mirrors `Workbook.evaluateClosure`'s driver and differs in exactly one
/// way: it keeps what it published. The engine's own journal is private
/// and would not answer the question anyway — it records that a cell was
/// published, not what shape the value had before `scalarOf` narrowed it.
const Driver = struct {
    wb: *Workbook,
    model: *WorkbookEnv,
    arena: Allocator,
    /// Per-evaluation scratch, reset at the top of every `vtEvaluate`.
    ///
    /// §9.1's profile: one run-lifetime arena absorbed every formula's
    /// parse and evaluator scratch — ~4.3 KiB per formula cell held
    /// until the end of `prepare`, ~350 MiB of the named workload's
    /// 643 MiB peak — for data that is dead the moment `evaluateOne`
    /// returns. What must outlive the evaluation (the published value's
    /// text or matrix) is duped into `arena` at the seam below; the
    /// `reads` slices are consumed synchronously by the engine's
    /// `noteReads` before its next `evaluate` call, so the deferred
    /// reset never invalidates a live borrow.
    scratch: workbook_mod.fill_probe.Arena,
    gpa: Allocator,
    opts: workbook_mod.EvaluateOptions,
    /// §5.5's seam through the evaluation phase. The engine takes no
    /// poller of its own, and one cell is the natural interval: below it
    /// there is nothing to interrupt, and above it a large workbook
    /// would be one unpollable stretch — exactly the shape M5d1 removed
    /// from the archive layer.
    watch: *const control.Watch,

    published: std.ArrayListUnmanaged(Published) = .empty,
    /// Where each cell sits in `published`.
    ///
    /// The list keeps its order — `stage` walks it per sheet and the
    /// projection is handed the result — but a shape note and a publish
    /// each looked their own cell up by scanning it, which made a run
    /// cost O(cells²) and was, after M5d4's other fixes, the largest
    /// single cost left in the pipeline. Keyed by `cellKey`'s packed
    /// eight bytes rather than the twelve-byte `CellRef` (§9.1 M10k):
    /// the map holds an entry per evaluable cell through staging, and
    /// the format's own bounds leave the wider key restating padding.
    published_at: std.AutoHashMapUnmanaged(u64, u32) = .empty,
    /// The whole array a cell last published, when it published one —
    /// run-arena-backed, so it outlives the evaluation. §5.6h's slave
    /// synthesis (M7b1) is the one reader, because a legacy CSE's
    /// tails are not evaluable nodes and their file caches are
    /// maintained from exactly this. Keyed off the record rather than
    /// carried on it (§9.1 M10d): almost no cell publishes an array,
    /// and an optional matrix was a third of every `Published`.
    matrices: std.AutoHashMapUnmanaged(engine.env.CellRef, engine.value.Matrix) = .empty,
    /// A plane-2 refusal with the detail the engine's own `PlaneTwo`
    /// cannot carry.
    refused_plane: ?engine.decode.PlaneTwo = null,
    refused_at: ?engine.env.CellRef = null,
    /// A package failure that is not a refusal at all.
    failure: ?Error = null,

    fn deinit(self: *Driver) void {
        self.published.deinit(self.gpa);
        self.published_at.deinit(self.gpa);
        self.matrices.deinit(self.gpa);
        self.scratch.deinit();
    }

    /// The matrix riding a cell's last publish, or null.
    fn matrixOf(self: *const Driver, cell: engine.env.CellRef) ?engine.value.Matrix {
        return self.matrices.get(cell);
    }

    /// Append one entry and record where it landed.
    fn track(self: *Driver, p: Published) error{OutOfMemory}!void {
        try self.published.append(self.gpa, p);
        errdefer _ = self.published.pop();
        try self.published_at.put(self.gpa, cellKey(p.cell), @intCast(self.published.items.len - 1));
    }

    fn host(self: *Driver) engine.iterate.Host {
        return .{ .ctx = self, .vtable = &host_vtable };
    }

    const host_vtable: engine.iterate.Host.VTable = .{
        .evaluate = vtEvaluate,
        .publish = vtPublish,
        .retract = vtRetract,
    };

    fn of(ctx: *anyopaque) *Driver {
        return @ptrCast(@alignCast(ctx));
    }

    fn vtEvaluate(
        ctx: *anyopaque,
        cell: engine.env.CellRef,
        key: engine.draws.Key,
    ) error{OutOfMemory}!engine.iterate.Produced {
        const self = of(ctx);

        // Before the work, not after: a cell already cancelled when its
        // turn comes should not be evaluated at all. `refused` is how
        // the engine is told to stop and roll back — it has no
        // cancellation arm — and `failure` is what turns that back into
        // `error.Cancelled` for the caller, checked before the outcome.
        self.watch.poller().check() catch {
            self.failure = Error.Cancelled;
            return .{ .refused = .FormulaLimitExceeded };
        };

        const text = (self.model.formulaAt(cell) catch |e| switch (e) {
            error.OutOfMemory => return error.OutOfMemory,
            else => {
                self.failure = Error.SheetNotFound;
                return .{ .ok = .{ .value = .{ .scalar = .blank } } };
            },
        }) orelse return .{ .ok = .{ .value = .{ .scalar = .blank } } };

        // The previous evaluation's scratch dies here, not at the end
        // of the run: its `reads` were consumed by the engine's
        // `noteReads` before this call could happen, and its value was
        // duped below before it crossed the seam. `.retain_capacity`
        // keeps the high-water chunks of one formula, so the steady
        // state allocates nothing.
        _ = self.scratch.reset(.retain_capacity);

        const one = self.wb.evaluateOne(self.scratch.allocator(), self.model, cell, text, self.opts, key) catch |e| switch (e) {
            error.OutOfMemory => return error.OutOfMemory,
            else => {
                self.failure = e;
                return .{ .ok = .{ .value = .{ .scalar = .blank } } };
            },
        };
        return switch (one) {
            .refused => |r| blk: {
                const plane = Workbook.planeOfRefusal(r);
                self.refused_plane = plane;
                self.refused_at = cell;
                break :blk .{ .refused = plane };
            },
            .ok => |x| blk: {
                // Recorded here rather than in `publish` because a cell
                // can be evaluated and never published (a refusal
                // between the two), and the gate still wants its shape.
                self.noteShape(cell, x.shape) catch return error.OutOfMemory;
                // The one thing that outlives this evaluation. The
                // engine holds it across passes (`held`), `publish`
                // hands it to the model, and `stage` reads it back out
                // of `published` — all after the scratch reset above
                // has run again. Text and matrix payloads therefore
                // move to the run arena; numbers, booleans, errors and
                // blanks are value types and cost nothing.
                const owned = dupeSnapshot(self.arena, x.value) catch return error.OutOfMemory;
                break :blk .{ .ok = .{ .value = owned, .reads = x.reads } };
            },
        };
    }

    fn noteShape(self: *Driver, cell: engine.env.CellRef, shape: engine.value.Shape) !void {
        if (self.published_at.get(cellKey(cell))) |i| {
            self.published.items[i].shape = shape;
            return;
        }
        try self.track(.{
            .cell = cell,
            .shape = shape,
            .has_value = false,
        });
    }

    fn vtPublish(
        ctx: *anyopaque,
        cell: engine.env.CellRef,
        v: engine.iterate.Snapshot,
    ) error{OutOfMemory}!void {
        const self = of(ctx);
        // §5.8a (M7a): the model half decides placement — a spilled
        // array's anchor reads its top-left with owned tails placed, a
        // blocked one reads `#SPILL!` with the class recorded. The
        // shape in `published` is still `evaluate`'s, which is what the
        // pre-M7 persistence gate reads.
        const scalar = self.model.publishResult(cell, v) catch |e| switch (e) {
            error.OutOfMemory => return error.OutOfMemory,
            else => blk: {
                self.failure = Error.SheetNotFound;
                break :blk engine.value.ScalarValue.blank;
            },
        };
        const matrix: ?engine.value.Matrix = switch (v) {
            .array => |m| m,
            .scalar => null,
        };
        if (matrix) |m| {
            try self.matrices.put(self.gpa, cell, m);
        } else {
            _ = self.matrices.remove(cell);
        }
        if (self.published_at.get(cellKey(cell))) |i| {
            const p = &self.published.items[i];
            p.setValue(scalar);
            p.has_value = true;
            // `shape` is deliberately not touched: the entry `evaluate`
            // made carries the result's shape, and that — not the
            // scalar the anchor's coordinate reads — is what the
            // pre-M7 gate refuses on.
            return;
        }
        var fresh: Published = .{
            .cell = cell,
            .shape = v.shape(),
            .has_value = true,
        };
        fresh.setValue(scalar);
        try self.track(fresh);
    }

    /// One publish, undone. A refused run replays every one of these in
    /// reverse (§5.6c's "zero mutation"), so the record has to shrink
    /// with the layer — a staged set that outlived a rollback would
    /// write values the run decided not to keep.
    fn vtRetract(ctx: *anyopaque, cell: engine.env.CellRef) void {
        const self = of(ctx);
        self.model.retractResult(cell);
        _ = self.matrices.remove(cell);
        const found = self.published_at.fetchRemove(cellKey(cell)) orelse return;
        const at = found.value;
        _ = self.published.orderedRemove(at);
        // A rollback replays the journal backwards, so the entry being
        // dropped is normally the last one and this repairs nothing. It
        // is a loop because "normally" is not "always": a cell whose
        // shape was noted but which never published leaves an entry
        // behind the one being removed.
        for (self.published.items[at..]) |p| {
            if (self.published_at.getPtr(cellKey(p.cell))) |slot| slot.* -= 1;
        }
    }
};

/// Move a snapshot's borrowed payload out of the evaluation scratch and
/// into `a` (the run arena). Only `.text` and `.err.rich` carry bytes;
/// a matrix additionally owns its cell slice. Everything else is a
/// value type and passes through untouched.
fn dupeSnapshot(a: Allocator, v: engine.iterate.Snapshot) Allocator.Error!engine.iterate.Snapshot {
    return switch (v) {
        .scalar => |s| .{ .scalar = try dupeScalar(a, s) },
        .array => |m| blk: {
            const cells = try a.alloc(engine.value.ScalarValue, m.cells.len);
            for (m.cells, cells) |src, *dst| dst.* = try dupeScalar(a, src);
            break :blk .{ .array = .{ .rows = m.rows, .cols = m.cols, .cells = cells } };
        },
    };
}

fn dupeScalar(a: Allocator, v: engine.value.ScalarValue) Allocator.Error!engine.value.ScalarValue {
    return switch (v) {
        .text => |t| .{ .text = try a.dupe(u8, t) },
        .err => |e| switch (e) {
            .known => v,
            .rich => |spelling| .{ .err = .{ .rich = try a.dupe(u8, spelling) } },
        },
        else => v,
    };
}

// ─── §5.7.3 step 3: values become bytes ──────────────────────────

/// One staged cell, for the embedding preflight's benefit.
///
/// It carries the *part* rather than the sheet index because that is
/// what a coverage names, and only the cells whose bytes actually moved:
/// a publication that matched the cached value produced no edit, and an
/// unchanged byte cannot invalidate a hash.
const StagedCell = struct {
    part: []const u8,
    row: u32,
    col: u32,
};

const Staged = struct {
    parts: []const recalc_txn.StagedPart,
    cells: []const StagedCell,
    cells_written: u32,
};

const StageResult = union(enum) {
    ok: Staged,
    /// The plane alone, so the caller routes it through §5.7.7's census
    /// like every other plane-2 refusal rather than deciding here.
    refused: engine.decode.PlaneTwo,
};

/// The declared range of a legacy CSE anchor, from the scan: a
/// `<f t="array" ref="…">` whose ref parses and starts at the anchor.
/// Anything else answers null and the patcher's own gate names the
/// refusal pre-mutation.
fn cseDeclaredRange(cells: []const engine.decode.SheetCell, cell: engine.env.CellRef) ?coords.Range {
    const sc = sheetCellAt(cells, cell.row, cell.col) orelse return null;
    const f = sc.formula orelse return null;
    const kind = f.kind orelse return null;
    if (!std.mem.eql(u8, kind, "array")) return null;
    const raw = f.ref orelse return null;
    const range = (coords.parseRange(raw, .{
        .dollar = .accept,
        .case = .insensitive,
    }) catch return null).normalized();
    if (range.first.row.oneBased() != cell.row.oneBased() or
        range.first.col.zeroBased() != cell.col.zeroBased()) return null;
    return range;
}

fn sheetCellAt(cells: []const engine.decode.SheetCell, row: coords.Row, col: coords.Col) ?engine.decode.SheetCell {
    var lo: usize = 0;
    var hi: usize = cells.len;
    while (lo < hi) {
        const mid = lo + (hi - lo) / 2;
        const c = cells[mid];
        if (c.row.oneBased() < row.oneBased() or
            (c.row == row and c.col.zeroBased() < col.zeroBased()))
        {
            lo = mid + 1;
        } else if (c.row == row and c.col == col) {
            return c;
        } else {
            hi = mid;
        }
    }
    return null;
}

/// §5.6h at the staging boundary (M7b1): let D be the declared range
/// and R the anchor's published array. Only a 1×1 R broadcasts — it
/// fills every cell of D (an error R propagates the same way); a
/// non-scalar R places by coordinate, `#N/A` wherever D extends beyond
/// R in either dimension, surplus of R truncated. Applied to the FILE's
/// slave caches, which §5.7.3 says "keep `<f>` any-shape, gain `<v>`".
fn synthesizeCseSlaves(
    a: Allocator,
    pubs: *std.ArrayListUnmanaged(engine.resolved.Publication),
    driver: *const Driver,
    p: Published,
    decl: coords.Range,
    run: RunInputs,
    sheet_idx: u32,
) error{OutOfMemory}!void {
    const rows_d = decl.rowCount();
    const cols_d = decl.colCount();
    var i: u32 = 0;
    while (i < rows_d) : (i += 1) {
        var j: u32 = 0;
        while (j < cols_d) : (j += 1) {
            if (i == 0 and j == 0) continue; // the anchor's own cell
            const row = coords.Row.fromOneBased(decl.first.row.oneBased() + i) catch continue;
            const col = coords.Col.fromZeroBased(decl.first.col.zeroBased() + j) catch continue;
            // A covered cell with a formula of its own publishes for
            // itself — the graph never made it a tail (M7a).
            const target: engine.env.CellRef = .{
                .sheet = engine.env.SheetIndex.fromInt(sheet_idx),
                .row = row,
                .col = col,
            };
            if (driver.published_at.get(cellKey(target)) != null) continue;
            const elem: engine.value.ScalarValue = if (driver.matrixOf(p.cell)) |m|
                (if (m.rows == 1 and m.cols == 1)
                    // A 1×1 R broadcasts — the same rule as a scalar,
                    // spelled per §5.6h so a one-element array does not
                    // fill the rest of D with `#N/A`.
                    m.at(0, 0)
                else if (i < m.rows and j < m.cols)
                    m.at(i, j)
                else
                    engine.value.ScalarValue.errorOf(.na))
            else
                p.value();
            try pubs.append(a, .{
                .row = row,
                .col = col,
                .result = engine.value.publish(elem, run.fidelity),
                .origin = .computed,
                .shape = .{ .rows = 1, .cols = 1 },
                .dialect = .legacy,
            });
        }
    }
}

fn stage(
    wb: *Workbook,
    gpa: Allocator,
    a: Allocator,
    model: *WorkbookEnv,
    driver: *Driver,
    run: RunInputs,
    opts: Options,
) Error!StageResult {
    // The growing lists live in `gpa` and the arena receives one
    // exact-size copy of each at the end: a list that grows *inside* an
    // arena strands every abandoned backing buffer until the arena
    // dies, which is where a third of §9.1's staging footprint went.
    var parts: std.ArrayListUnmanaged(recalc_txn.StagedPart) = .empty;
    defer parts.deinit(gpa);
    var touched: std.ArrayListUnmanaged(StagedCell) = .empty;
    defer touched.deinit(gpa);
    var written: u32 = 0;

    // The sheet past which the driver's published list and index have
    // no reader: each sheet's publication build below is their last
    // read, so on that sheet they die before the projection — the
    // 6.7 MB pair was resident through §9.1's peak instant duplicating
    // what `pubs` had already copied (M10i).
    var last_published_sheet: ?u32 = null;
    for (driver.published.items) |p| {
        if (!p.has_value) continue;
        const s = p.cell.sheet.toInt();
        if (last_published_sheet == null or s > last_published_sheet.?) {
            last_published_sheet = s;
        }
    }

    var sheet_idx: u32 = 0;
    while (sheet_idx < wb.sheetCount()) : (sheet_idx += 1) {
        // A count rather than an `any` probe: it is the same walk, and
        // it lets `pubs` allocate its backing once instead of walking
        // the growth ladder per sheet.
        var expected: u32 = 0;
        for (driver.published.items) |p| {
            if (p.has_value and p.cell.sheet.toInt() == sheet_idx) expected += 1;
        }
        if (expected == 0) continue;

        const ws = try wb.sheet(sheet_idx);
        const part_name = try ws.resolvePartName();
        const part = (try wb.store.part(part_name)) orelse return Error.MissingSheetPart;

        // §9.1 (M10c): everything the plan reads — the scan, the
        // publications, the projection — lives and dies inside this
        // block. None of it is resident when pass three's output
        // buffer exists, and the plan itself is bounded by the edits
        // and their replacement texts.
        var planned: engine.resolved.PlannedPatch = blk: {
            // The same scan the model was built from, re-run because the
            // model keeps *cells* and the projection needs *spans*. Same
            // bytes, same options — `resolved.project` requires the accepted
            // scan of the source it is patching, and a second scan under
            // different options would be a second opinion about the document.
            // It runs BEFORE the publications are built since M7b1: §5.6h's
            // slave synthesis reads each anchor's declared range from it.
            var scan = switch (try engine.decode.scanSheet(gpa, part.bytes, model.strings.items, .{
                .limits = opts.limits,
                .fidelity = run.fidelity,
                .date_system = model.calc.date_system,
                // §9.1 M10l: the model's scan of the same bytes already
                // produced these counts, so the re-scan's record lists
                // allocate once instead of doubling to the peak.
                .size_hints = model.sheet_scan_counts[sheet_idx],
            })) {
                .ok => |s| s,
                .refused => |r| return .{ .refused = r.planeTwo() },
            };
            defer scan.deinit();

            // Borrowed by the projection (§9.1 M10f: each `Target`
            // names its publication by index instead of embedding an
            // 80-byte copy), so the list is block-local: `gpa`-backed,
            // pre-sized to the count above, alive until the plan is
            // built, freed before the splice.
            var pubs: std.ArrayListUnmanaged(engine.resolved.Publication) = .empty;
            defer pubs.deinit(gpa);
            try pubs.ensureTotalCapacityPrecise(gpa, expected);
            for (driver.published.items) |p| {
                if (!p.has_value) continue;
                if (p.cell.sheet.toInt() != sheet_idx) continue;
                const dialect = model.evalEnv().dialectOf(p.cell) catch |e| switch (e) {
                    error.OutOfMemory => return Error.OutOfMemory,
                    // A dialect the metadata layer could not resolve is a
                    // pre-mutation refusal, never a guess (§5.3b).
                    else => return .{ .refused = .FormulaUnsupportedConstruct },
                };
                try pubs.append(gpa, .{
                    .row = p.cell.row,
                    .col = p.cell.col,
                    .result = engine.value.publish(p.value(), run.fidelity),
                    .origin = .computed,
                    .shape = p.shape,
                    .dialect = dialect,
                    // §5.8b: what the model placed travels with the
                    // publication — the patcher consumes the outcome, never
                    // re-decides it. Tail publications land with the first
                    // committed transition reference; until one exists the
                    // anchor's own refusal precedes every tail on every
                    // reachable path.
                    .role = if (model.spillOutcomeOf(p.cell)) |o| .{ .da_anchor = o } else .plain,
                });
                // A legacy CSE's slaves are not evaluable nodes; their file
                // caches are maintained here, from the anchor's own array,
                // by §5.6h's placement rule — never by re-decision.
                if (dialect == .legacy) {
                    if (cseDeclaredRange(scan.cells, p.cell)) |decl| {
                        try synthesizeCseSlaves(gpa, &pubs, driver, p, decl, run, sheet_idx);
                    }
                }
            }
            if (pubs.items.len == 0) continue;

            if (last_published_sheet.? == sheet_idx) {
                driver.published.clearAndFree(gpa);
                driver.published_at.clearAndFree(gpa);
            }

            var deltas: engine.resolved.StagedDeltas = .{ .publications = pubs.items };
            var projected = engine.resolved.project(gpa, part.bytes, &scan, &deltas) catch |e| switch (e) {
                error.OutOfMemory => return Error.OutOfMemory,
                // The set is fresh per sheet and consumed once; a second
                // consume is a bookkeeping bug, not a workbook statement.
                error.DeltasAlreadyConsumed => unreachable,
            };
            // The publications stay resident: the projection's targets
            // read them by index until the plan below has rendered
            // every replacement into its own arena (§9.1 M10f) — the
            // block's defer frees them before the splice. The scan's
            // cell records still drop here (§9.1 M10d): the projection
            // copied the per-cell facts it gates on, so only the
            // records' STRINGS (borrowed from `part.bytes` since M10h,
            // arena-owned when decoding forced a copy) and the slots
            // need to outlive this.
            scan.releaseCells();

            switch (projected) {
                .refused => |r| return .{ .refused = r.planeTwo() },
                .ok => |*projection| {
                    defer projection.deinit();
                    switch (try engine.resolved.plan(projection, gpa)) {
                        .ok => |p| break :blk p,
                        // Gate two: the pre-M7 spill gate, plus every shape
                        // a patch cannot be confined over. Nothing has been
                        // written — the plan runs both passes before pass
                        // three produces a byte — and no candidate exists yet.
                        .refused => |r| return .{ .refused = r.planeTwo() },
                    }
                },
            }
        };
        defer planned.deinit();

        if (planned.edits.len == 0) continue;

        try parts.append(gpa, .{
            .name = try a.dupe(u8, part_name),
            // Pass three splices straight into the stage arena: the
            // rewritten part exists once, not twice across the seam.
            .bytes = try planned.splice(a, part.bytes),
        });
        var last: ?engine.resolved.CellSite = null;
        for (planned.edits) |e| {
            if (last) |l| {
                if (l.row == e.cell.row and l.col == e.cell.col) continue;
            }
            last = e.cell;
            written += 1;
            try touched.append(gpa, .{
                .part = part_name,
                .row = e.cell.row,
                .col = e.cell.col,
            });
        }
    }

    return .{ .ok = .{
        .parts = try a.dupe(recalc_txn.StagedPart, parts.items),
        .cells = try a.dupe(StagedCell, touched.items),
        .cells_written = written,
    } };
}

// ─── gate three: the embedding preflight (§5.7.1 step 3b) ────────

/// Whether any staged cell landed inside a coverage.
///
/// **Any overlap, not any hash mismatch.** A coverage's hash binds to a
/// canonical row payload, and a changed `<v>` inside that row changes
/// the payload by construction — the type letter, the canonical number,
/// or the folded text. Recomputing the hash to confirm what the edit
/// already proves would add a second canonicalizer to keep in sync with
/// the one the embedding arc shipped, and would answer the same question.
///
/// Only cells the patch actually rewrote are considered. A recalc that
/// republished the value a cell already carried produced no edit, so it
/// is not a mutation and cannot make a vector stale — which is what
/// makes recalculating an embedded workbook twice legal.
fn staleCoverage(wb: *Workbook, cells: []const StagedCell) Error!bool {
    if (cells.len == 0) return false;

    // A workbook whose embedding index will not parse is not one this
    // preflight can clear, and it is not this row's to diagnose either:
    // `embeddings()` already refuses it by name.
    //
    // The call populates the workbook's lazy coverage cache, which
    // borrows the index / vec / hashes part bytes. A recalc never
    // rewrites any of those three, and §5.7.4's whole-generation
    // retention keeps the bytes alive regardless, so the cache stays
    // valid across the swap that may follow.
    const state = try wb.embeddings();
    const view = switch (state) {
        .present => |v| v,
        // A stripped index leaves a recovery record and no coverages, so
        // there is nothing a staged cell could overlap.
        .stripped, .absent => return false,
    };

    for (view.coverages) |cv| {
        const cov = cv.coverage;
        var buf: [512]u8 = undefined;
        const want = std.fmt.bufPrint(&buf, "xl/{s}", .{cov.worksheet_target}) catch continue;
        for (cells) |c| {
            if (!std.mem.eql(u8, c.part, want)) continue;
            const r = cov.parsed_range;
            if (c.row < r.first.row or c.row > r.last.row) continue;
            if (c.col < r.first.col or c.col > r.last.col) continue;
            return true;
        }
    }
    return false;
}

// ─── tests ───────────────────────────────────────────────────────

const testing = std.testing;
const PartStore = @import("store.zig").PartStore;

test {
    // The public surface here is reached from two forwarder bodies in
    // `workbook.zig`, so nothing else analyses it.
    testing.refAllDecls(@This());
}

const ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ct_sheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const ct_workbook = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const ct_rels = "application/vnd.openxmlformats-package.relationships+xml";
const ct_metadata = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";
const rel_worksheet = ns_r ++ "/worksheet";
const rel_officedoc = ns_r ++ "/officeDocument";

const sheet_part = "xl/worksheets/sheet1.xml";

/// `B1 = A1+1` with a cache that says otherwise. A recalc has to have
/// something to change, or every identity below is trivially true.
const sheet_stale =
    "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
    "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>999</v></c>" ++
    "</row></sheetData></worksheet>";

/// The same two cells with no formula anywhere.
const sheet_no_formula =
    "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
    "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>999</v></c>" ++
    "</row></sheetData></worksheet>";

const metadata_dynamic_array =
    "<metadata xmlns=\"" ++ ns_main ++ "\" xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\">" ++
    "<metadataTypes count=\"1\"><metadataType name=\"XLDAPR\" minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\" cellMeta=\"1\"/></metadataTypes>" ++
    "<futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst><ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\">" ++
    "<xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/></ext></extLst></bk></futureMetadata>" ++
    "<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata></metadata>";

const Fixture = struct {
    sheet: []const u8 = sheet_stale,
    calc_pr: []const u8 = "<calcPr calcId=\"191029\"/>",
    /// Content ahead of `<sheets>` — a `<bookViews>` block, say.
    pre_sheets: []const u8 = "",
    /// `xl/metadata.xml`, for the dynamic-array dialect. Absent means
    /// every cell is legacy, which is what a workbook without the part
    /// actually is.
    metadata: ?[]const u8 = null,
    /// An embedding index over `Sheet1!B1:B1`, for the staleness
    /// preflight. The vectors are one f32 lane of zeros — the preflight
    /// reads coverage geometry, never a vector.
    embeddings: bool = false,
    /// `xl/calcChain.xml` plus its rel and content type, so §5.7.5's
    /// removal has something to remove.
    calc_chain: bool = false,
    /// `xl/styles.xml` plus its rel, for the styles plan's fold (S3d
    /// slice 1). Absent means the fold creates the part.
    styles: ?[]const u8 = null,
};

fn writeFixture(gpa: Allocator, io: std.Io, dir: []const u8, name: []const u8, f: Fixture) ![]u8 {
    const path = try std.fs.path.join(gpa, &.{ dir, name });
    errdefer gpa.free(path);

    var store = try PartStore.fresh(gpa, io);
    defer store.deinit();

    try store.addPart("_rels/.rels", ct_rels, "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" ++
        "<Relationship Id=\"rId1\" Type=\"" ++ rel_officedoc ++ "\" Target=\"xl/workbook.xml\"/>" ++
        "</Relationships>");

    const wb_xml = try std.fmt.allocPrint(
        gpa,
        "<workbook xmlns=\"" ++ ns_main ++ "\" xmlns:r=\"" ++ ns_r ++ "\">{s}" ++
            "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>{s}</workbook>",
        .{ f.pre_sheets, f.calc_pr },
    );
    defer gpa.free(wb_xml);
    try store.addPart("xl/workbook.xml", ct_workbook, wb_xml);

    var rels: std.ArrayListUnmanaged(u8) = .empty;
    defer rels.deinit(gpa);
    try rels.appendSlice(gpa, "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" ++
        "<Relationship Id=\"rId1\" Type=\"" ++ rel_worksheet ++ "\" Target=\"worksheets/sheet1.xml\"/>");
    if (f.calc_chain) {
        try rels.appendSlice(gpa, "<Relationship Id=\"rId2\" Type=\"" ++
            recalc_txn.calc_chain_rel_type ++ "\" Target=\"calcChain.xml\"/>");
    }
    if (f.styles != null) {
        try rels.appendSlice(gpa, "<Relationship Id=\"rId9\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
    }
    try rels.appendSlice(gpa, "</Relationships>");
    try store.addPart("xl/_rels/workbook.xml.rels", ct_rels, rels.items);

    try store.addPart(sheet_part, ct_sheet, f.sheet);
    if (f.calc_chain) {
        try store.addPart(
            "xl/calcChain.xml",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml",
            "<calcChain xmlns=\"" ++ ns_main ++ "\"><c r=\"B1\" i=\"1\"/></calcChain>",
        );
    }
    if (f.metadata) |m| try store.addPart("xl/metadata.xml", ct_metadata, m);
    if (f.styles) |s| try store.addPart("xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml", s);
    if (f.embeddings) try addEmbeddingParts(gpa, &store);

    try store.save(io, path);
    return path;
}

/// A minimal but real embedding index covering `Sheet1!B1:B1`.
fn addEmbeddingParts(gpa: Allocator, store: *PartStore) !void {
    const index =
        "<embeddings xmlns=\"" ++ embedding_part.INDEX_NAMESPACE ++ "\" version=\"1\" model=\"test-model\" dim=\"2\" dtype=\"f32\" hash_algo=\"xxh3-64\">" ++
        "<coverage id=\"c1\" worksheet_target=\"worksheets/sheet1.xml\" range=\"B1:B1\" column=\"B\" count=\"1\" include_formulas=\"true\" vec_rId=\"rId1\" hash_rId=\"rId2\"/>" ++
        "</embeddings>";
    try store.addPart(embedding_part.INDEX_PART_NAME, "application/xml", index);
    try store.addPart(embedding_part.INDEX_RELS_PART_NAME, ct_rels, "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" ++
        "<Relationship Id=\"rId1\" Type=\"" ++ embedding_part.REL_TYPE_VEC ++ "\" Target=\"c1/vec.bin\"/>" ++
        "<Relationship Id=\"rId2\" Type=\"" ++ embedding_part.REL_TYPE_HASH ++ "\" Target=\"c1/hashes.bin\"/>" ++
        "</Relationships>");

    // One f32 lane pair of zeros. The preflight reads coverage geometry
    // and never a vector, but the parser validates both headers against
    // the declared count, so they have to be real.
    var vec: [embedding_part.VEC_HEADER_BYTES + 8]u8 = @splat(0);
    _ = embedding_part.writeVecHeader(&vec, .{
        .version = embedding_part.WIRE_VERSION,
        .count = 1,
        .dim = 2,
        .dtype = .f32,
    });
    try store.addPart("xl/zlsxEmbeddings/c1/vec.bin", "application/octet-stream", &vec);

    var hashes: [embedding_part.HASH_HEADER_BYTES + 8]u8 = @splat(0);
    _ = embedding_part.writeHashHeader(&hashes, .{
        .version = embedding_part.WIRE_VERSION,
        .count = 1,
    });
    try store.addPart("xl/zlsxEmbeddings/c1/hashes.bin", "application/octet-stream", &hashes);
    _ = gpa;
}

/// The sentinel is part of the type: `realPathFileAlloc` allocates
/// `len + 1` and a `[]u8` return would free one byte short of what it
/// asked for. The allocator notices.
fn tmpPath(gpa: Allocator, io: std.Io, tmp: *testing.TmpDir) ![:0]u8 {
    return tmp.dir.realPathFileAlloc(io, ".", gpa);
}

fn readAll(gpa: Allocator, io: std.Io, path: []const u8) ![]u8 {
    var f = try std.Io.Dir.cwd().openFile(io, path, .{});
    defer f.close(io);
    const size = (try f.stat(io)).size;
    const buf = try gpa.alloc(u8, @intCast(size));
    errdefer gpa.free(buf);
    var r = f.reader(io, &.{});
    try r.interface.readSliceAll(buf);
    return buf;
}

/// The run every test below uses unless it needs a different one. The
/// clock and the seed are fixed because §5.5 says a run is reproducible
/// from its inputs, and a test that read either from the environment
/// would be asserting something else.
const fixed_run: RunInputs = .{
    .now_utc_ms = 1_700_000_000_000,
    .rng_seed = 0x5EED_1A2,
    .limits = .{},
};

fn cellCache(ws: *Worksheet, ref: []const u8) ![]const u8 {
    const view = try ws.ensureParsed();
    for (view.rows) |row| {
        for (row.cells) |c| {
            if (std.mem.eql(u8, c.ref, ref)) return c.raw_value orelse "";
        }
    }
    return error.CellNotFound;
}

// ─── the pipeline actually runs ──────────────────────────────────

test "recalculate: a stale cache becomes the value the formula says" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();

    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);

    try testing.expectEqual(@as(u32, 1), report.sheets_patched);
    try testing.expectEqual(@as(u32, 1), report.cells_written);
    try testing.expect(!report.kept_stale);
    // The swap happened: one generation retained, and the workbook's own
    // typed view now reads through the new bytes.
    try testing.expectEqual(@as(usize, 1), wb.retained.items.len);
    try testing.expectEqualStrings("2", try cellCache(try wb.sheet(0), "B1"));

    // §5.7.6's truthful producer state, at the byte level.
    const part = (try wb.store.part("xl/workbook.xml")).?;
    try testing.expect(std.mem.indexOf(u8, part.bytes, "calcId=\"0\"") != null);
    try testing.expect(std.mem.indexOf(u8, part.bytes, "fullCalcOnLoad=\"1\"") != null);
}

test "§9.1d: the report carries the run's admitted dependency edges" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);

    // One formula whose only precedent is a literal. The graph carries
    // no node for a constant, so a formula that ran contributes zero
    // edges — the field counts edges, not formulas.
    {
        const path = try writeFixture(a, io, dir, "one.xlsx", .{});
        defer a.free(path);
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        var report = try wb.recalculate(a, io, fixed_run, .{});
        defer report.deinit(a);
        try testing.expectEqual(@as(u64, 1), report.cells_written);
        try testing.expectEqual(@as(u64, 0), report.dependency_edges);
    }

    // Three formulas, and the literal `A1` still contributes nothing:
    // C1→B1, D1→{C1,B1} — three edges over three formula cells.
    {
        const path = try writeFixture(a, io, dir, "chain.xlsx", .{
            .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
                "<c r=\"A1\"><v>1</v></c>" ++
                "<c r=\"B1\"><f>A1+1</f><v>999</v></c>" ++
                "<c r=\"C1\"><f>B1+A1</f><v>999</v></c>" ++
                "<c r=\"D1\"><f>C1+B1</f><v>999</v></c>" ++
                "</row></sheetData></worksheet>",
        });
        defer a.free(path);
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        var report = try wb.recalculate(a, io, fixed_run, .{});
        defer report.deinit(a);
        try testing.expectEqual(@as(u64, 3), report.dependency_edges);
    }

    // No formula, no graph, and the field says so rather than carrying a
    // stale count from a previous run's counters.
    {
        const path = try writeFixture(a, io, dir, "flat.xlsx", .{ .sheet = sheet_no_formula });
        defer a.free(path);
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        var report = try wb.recalculate(a, io, fixed_run, .{});
        defer report.deinit(a);
        try testing.expectEqual(@as(u64, 0), report.dependency_edges);
    }
}

test "saveWithRecalc: the file holds what the recalc computed" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();

    var report = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
    defer report.deinit(a);
    try testing.expectEqual(@as(u32, 1), report.cells_written);
    try testing.expect(!report.durability.warning);
    try testing.expectEqual(@as(usize, 1), wb.retained.items.len);

    var reopened = try Workbook.open(a, io, out);
    defer reopened.deinit();
    try testing.expectEqualStrings("2", try cellCache(try reopened.sheet(0), "B1"));
}

test "the pipeline removes the calc chain, part, rel and content type" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{ .calc_chain = true });
    defer a.free(src);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();
    var report = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
    defer report.deinit(a);
    try testing.expect(report.calc_chain_removed);

    // §5.7.5 is about the *file*, so the assertion is about the file:
    // reopened from disk, the part is gone and nothing still points at
    // it.
    var reopened = try Workbook.open(a, io, out);
    defer reopened.deinit();
    try testing.expect((try reopened.store.part("xl/calcChain.xml")) == null);
    const wb_rels = (try reopened.store.part("xl/_rels/workbook.xml.rels")).?;
    try testing.expect(std.mem.indexOf(u8, wb_rels.bytes, "calcChain.xml") == null);
    const ct = (try reopened.store.part("[Content_Types].xml")).?;
    try testing.expect(std.mem.indexOf(u8, ct.bytes, "calcChain") == null);
}

// ─── done-when 2: determinism ────────────────────────────────────

/// One recalc through `entry`, saved to `name`, returned as bytes.
fn runOnce(
    a: Allocator,
    io: std.Io,
    dir: []const u8,
    src: []const u8,
    name: []const u8,
    comptime file_transaction: bool,
) ![]u8 {
    const out = try std.fs.path.join(a, &.{ dir, name });
    defer a.free(out);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();

    if (file_transaction) {
        var report = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
        report.deinit(a);
    } else {
        var report = try wb.recalculate(a, io, fixed_run, .{});
        report.deinit(a);
        _ = try wb.store.saveControlled(io, out, .none);
    }
    return readAll(a, io, out);
}

test "determinism: equal RunInputs and equal bytes give byte-equal output" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(src);

    inline for (.{ true, false }) |file_transaction| {
        const first = try runOnce(a, io, dir, src, "a.xlsx", file_transaction);
        defer a.free(first);
        const second = try runOnce(a, io, dir, src, "b.xlsx", file_transaction);
        defer a.free(second);
        try testing.expectEqualSlices(u8, first, second);
    }

    // And the two entry points agree with each other, which is the
    // statement that `saveWithRecalc` really is `recalculate` plus a
    // file rather than a second pipeline.
    const via_file = try runOnce(a, io, dir, src, "c.xlsx", true);
    defer a.free(via_file);
    const via_memory = try runOnce(a, io, dir, src, "d.xlsx", false);
    defer a.free(via_memory);
    try testing.expectEqualSlices(u8, via_file, via_memory);
}

// ─── done-when 3: scoped idempotence ─────────────────────────────

test "idempotence: recalculating a recalculated workbook changes nothing" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(src);

    const once = try std.fs.path.join(a, &.{ dir, "once.xlsx" });
    defer a.free(once);
    const twice = try std.fs.path.join(a, &.{ dir, "twice.xlsx" });
    defer a.free(twice);

    {
        var wb = try Workbook.open(a, io, src);
        defer wb.deinit();
        var r = try wb.saveWithRecalc(a, io, once, fixed_run, .{});
        r.deinit(a);
    }
    {
        var wb = try Workbook.open(a, io, once);
        defer wb.deinit();
        var r = try wb.saveWithRecalc(a, io, twice, fixed_run, .{});
        defer r.deinit(a);
        // Nothing left to write: the caches already say what the
        // formulas say, and §5.7.3's transitions leave a correct cell
        // alone. The calc-state attributes §5.7.3 pins are already at
        // their post-recalc values, so the second pass is a no-op there
        // too — which is what makes the byte comparison below possible.
        try testing.expectEqual(@as(u32, 0), r.cells_written);
        try testing.expectEqual(@as(u32, 0), r.sheets_patched);
    }

    const first = try readAll(a, io, once);
    defer a.free(first);
    const second = try readAll(a, io, twice);
    defer a.free(second);
    try testing.expectEqualSlices(u8, first, second);
}

test "idempotence: the first pass changes exactly the sheet and the calc state" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(src);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();
    var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
    r.deinit(a);

    var before = try Workbook.open(a, io, src);
    defer before.deinit();
    var after = try Workbook.open(a, io, out);
    defer after.deinit();

    const names = try before.store.partNames();
    for (names) |n| {
        const b = (try before.store.part(n)).?;
        const c = (try after.store.part(n)) orelse return error.PartDisappeared;
        if (std.mem.eql(u8, n, sheet_part)) {
            try testing.expect(!std.mem.eql(u8, b.bytes, c.bytes));
        } else if (std.mem.eql(u8, n, "xl/workbook.xml")) {
            // The one part that may differ, and only in the two
            // attributes §5.7.6 pins.
            try testing.expect(std.mem.indexOf(u8, c.bytes, "calcId=\"0\"") != null);
        } else {
            try testing.expectEqualSlices(u8, b.bytes, c.bytes);
        }
    }
}

// ─── done-when 4: no-formula identity ────────────────────────────

test "no-formula identity: saveWithRecalc equals a plain staged-state save" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = sheet_no_formula });
    defer a.free(src);

    const recalced = try std.fs.path.join(a, &.{ dir, "recalced.xlsx" });
    defer a.free(recalced);
    const plain = try std.fs.path.join(a, &.{ dir, "plain.xlsx" });
    defer a.free(plain);

    {
        var wb = try Workbook.open(a, io, src);
        defer wb.deinit();
        var r = try wb.saveWithRecalc(a, io, recalced, fixed_run, .{});
        defer r.deinit(a);
        try testing.expectEqual(@as(u32, 0), r.cells_written);
        try testing.expectEqual(@as(u32, 0), r.sheets_patched);
        // Nothing to compute means nothing to retain: a no-op recalc
        // does not spend a generation.
        try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    }
    {
        var wb = try Workbook.open(a, io, src);
        defer wb.deinit();
        try wb.store.save(io, plain);
    }

    const x = try readAll(a, io, recalced);
    defer a.free(x);
    const y = try readAll(a, io, plain);
    defer a.free(y);
    try testing.expectEqualSlices(u8, x, y);
}

// ─── done-when 5: §5.7.9's ordering, proven ──────────────────────

test "ordering: an injected rename failure leaves memory AND the destination alone" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, base, dir, "in.xlsx", .{});
    defer a.free(src);
    // A destination that already exists, because "prior bytes intact" is
    // the interesting half of the promise and an absent file cannot show
    // it.
    const dest = try writeFixture(a, base, dir, "dest.xlsx", .{ .sheet = sheet_no_formula });
    defer a.free(dest);

    const before = try readAll(a, base, dest);
    defer a.free(before);

    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();

    const io = control.inject.wrap(base, .{ .fail_rename = true });
    try testing.expectError(error.AccessDenied, wb.saveWithRecalc(a, io, dest, fixed_run, .{}));

    // Memory: no generation retained, and B1 still reads the stale cache.
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));

    // Destination: the prior bytes, and no debris beside them.
    const after = try readAll(a, base, dest);
    defer a.free(after);
    try testing.expectEqualSlices(u8, before, after);
    try expectNoTempFiles(base, dir);
}

test "ordering: an injected sync failure is pre-commit too" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, base, dir, "in.xlsx", .{});
    defer a.free(src);
    const dest = try std.fs.path.join(a, &.{ dir, "absent.xlsx" });
    defer a.free(dest);

    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();

    // The FIRST `File.sync` is the temp file's, which sits above the
    // rename. The destination never existed, so the other half of
    // §5.7.9's promise applies: it is still absent.
    const io = control.inject.wrap(base, .{ .fail_file_sync_at = 1 });
    try testing.expectError(error.InputOutput, wb.saveWithRecalc(a, io, dest, fixed_run, .{}));

    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
    try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(base, dest, .{}));
    try expectNoTempFiles(base, dir);
}

test "ordering: a post-rename dir-fsync failure is a warning on a committed save" {
    // No directory fsync exists on Windows: `syncDir` returns clean
    // before the injected second sync can fire — same skip as the two
    // M5d1 siblings (`atomic_file.zig`, `store.zig`).
    if (@import("builtin").os.tag == .windows) return error.SkipZigTest;

    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, base, dir, "in.xlsx", .{});
    defer a.free(src);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();

    // The SECOND `File.sync` is the directory's, which runs after the
    // rename has committed and after the swap.
    const io = control.inject.wrap(base, .{
        .fail_file_sync_at = 2,
        .file_sync_error = error.InputOutput,
    });
    var report = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
    defer report.deinit(a);

    // Success, with the dormant slot flipped.
    try testing.expect(report.durability.warning);
    try testing.expectEqual(@as(i32, @backingInt(std.posix.E.IO)), report.durability.err_code);
    // And the swap already applied — that is the ordering claim.
    try testing.expectEqual(@as(usize, 1), wb.retained.items.len);
    try testing.expectEqualStrings("2", try cellCache(try wb.sheet(0), "B1"));

    var reopened = try Workbook.open(a, base, out);
    defer reopened.deinit();
    try testing.expectEqualStrings("2", try cellCache(try reopened.sheet(0), "B1"));
}

fn expectNoTempFiles(io: std.Io, dir: []const u8) !void {
    var d = try std.Io.Dir.cwd().openDir(io, dir, .{ .iterate = true });
    defer d.close(io);
    var it = d.iterate();
    while (try it.next(io)) |entry| {
        if (std.mem.startsWith(u8, entry.name, ".ztmp")) return error.TempFileLeftBehind;
    }
}

// ─── done-when 6: the commit span is non-cancellable ─────────────

test "cancellation: a cancel armed after the final poll cannot prevent the commit" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, base, dir, "in.xlsx", .{});
    defer a.free(src);

    // Pass one: count the polls. A deadline forces a clock read at every
    // one of them, so the injected `now` IS the poll counter — the same
    // mechanism M5d1 measures §5.5's bound with.
    const far: std.Io.Timestamp = .{ .nanoseconds = std.math.maxInt(i64) };
    var polls: u64 = 0;
    {
        const io = control.inject.wrap(base, .{});
        const out = try std.fs.path.join(a, &.{ dir, "count.xlsx" });
        defer a.free(out);
        var wb = try Workbook.open(a, base, src);
        defer wb.deinit();
        var run = fixed_run;
        run.deadline = far;
        var r = try wb.saveWithRecalc(a, io, out, run, .{});
        r.deinit(a);
        polls = control.inject.state.now_calls;
        try testing.expect(polls > 0);
    }

    // Pass two: the same save, with the cancel flag armed by the LAST
    // clock read — the one the final pre-rename poll performs. `check`
    // reads the token before the clock, so that poll passes; there is no
    // poll after it, so the commit region runs to completion. Setting the
    // flag one read earlier would have refused instead, which is what
    // makes this a statement about placement rather than about luck.
    var flag: u8 = 0;
    const out = try std.fs.path.join(a, &.{ dir, "committed.xlsx" });
    defer a.free(out);
    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();

    const io = control.inject.wrap(base, .{ .trip_at = polls, .trip_flag = &flag });
    var run = fixed_run;
    run.deadline = far;
    run.cancel = .{ .flag = &flag };

    var report = try wb.saveWithRecalc(a, io, out, run, .{});
    defer report.deinit(a);

    // The poll count is identical, which is what makes `trip_at` land
    // where the first pass said it would.
    try testing.expectEqual(polls, control.inject.state.now_calls);
    try testing.expectEqual(@as(u8, 1), flag);
    // Committed: swapped in memory and published on disk, with a token
    // that is triggered right now.
    try testing.expectEqual(@as(usize, 1), wb.retained.items.len);
    try testing.expectEqualStrings("2", try cellCache(try wb.sheet(0), "B1"));
    var reopened = try Workbook.open(a, base, out);
    defer reopened.deinit();
    try testing.expectEqualStrings("2", try cellCache(try reopened.sheet(0), "B1"));
}

test "cancellation: a cancel one poll earlier refuses, and changes nothing" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, base, dir, "in.xlsx", .{});
    defer a.free(src);

    const far: std.Io.Timestamp = .{ .nanoseconds = std.math.maxInt(i64) };
    var polls: u64 = 0;
    {
        const io = control.inject.wrap(base, .{});
        const out = try std.fs.path.join(a, &.{ dir, "count.xlsx" });
        defer a.free(out);
        var wb = try Workbook.open(a, base, src);
        defer wb.deinit();
        var run = fixed_run;
        run.deadline = far;
        var r = try wb.saveWithRecalc(a, io, out, run, .{});
        r.deinit(a);
        polls = control.inject.state.now_calls;
    }

    var flag: u8 = 0;
    const out = try std.fs.path.join(a, &.{ dir, "never.xlsx" });
    defer a.free(out);
    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();

    const io = control.inject.wrap(base, .{ .trip_at = polls - 1, .trip_flag = &flag });
    var run = fixed_run;
    run.deadline = far;
    run.cancel = .{ .flag = &flag };

    try testing.expectError(error.Cancelled, wb.saveWithRecalc(a, io, out, run, .{}));
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
    try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(base, out, .{}));
    try expectNoTempFiles(base, dir);
}

test "cancellation: a token already up before the run does nothing at all" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(src);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();

    var flag: u8 = 1;
    var run = fixed_run;
    run.cancel = .{ .flag = &flag };

    try testing.expectError(error.Cancelled, wb.recalculate(a, io, run, .{}));
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
}

test "cancellation: a token that fires between two cells rolls the run back" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    // Two formula cells, so there is a "between" for the cancel to
    // arrive in.
    const src = try writeFixture(a, base, dir, "in.xlsx", .{
        .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
            "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>999</v></c>" ++
            "<c r=\"C1\"><f>B1+1</f><v>999</v></c>" ++
            "</row></sheetData></worksheet>",
    });
    defer a.free(src);

    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();

    // A deadline makes every poll read the clock, so the injected clock
    // is a poll counter; tripping it on the second read arms the token
    // for the poll the second cell performs.
    var flag: u8 = 0;
    const io = control.inject.wrap(base, .{ .trip_at = 2, .trip_flag = &flag });
    var run = fixed_run;
    run.deadline = .{ .nanoseconds = std.math.maxInt(i64) };
    run.cancel = .{ .flag = &flag };

    try testing.expectError(error.Cancelled, wb.recalculate(a, io, run, .{}));
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "C1"));
}

test "a torn workbook with nothing to recalculate is StructuralEditIncomplete, not a no-op report" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "plain.xlsx", .{ .sheet = sheet_no_formula });
    defer a.free(path);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();
    wb.torn_edit = true;
    try testing.expectError(error.StructuralEditIncomplete, wb.recalculate(a, io, fixed_run, .{}));
    try testing.expectError(error.StructuralEditIncomplete, wb.saveWithRecalc(a, io, out, fixed_run, .{}));
    try testing.expectError(error.StructuralEditIncomplete, wb.markRecalcOnLoad());
}

test "recalc guard: the run-level verdict lands before the drive — a token armed for the drive's poll never fires over an added sheet" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, base, dir, "in.xlsx", .{
        .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
            "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>999</v></c>" ++
            "<c r=\"C1\"><f>B1+1</f><v>999</v></c>" ++
            "</row></sheetData></worksheet>",
    });
    defer a.free(src);

    // The same poll counter as the between-two-cells cancellation: the
    // token arms on the second clock read, which is the drive's first
    // per-cell poll (the graph build reads no clock). With the gate
    // ahead of the graph the drive is never reached and the
    // generation's verdict is what the caller hears; a gate moved below
    // the drive's first poll, or deleted, would say `Cancelled` here —
    // the bound this pin holds is "above the drive"; "above the graph"
    // is the placement, read at the call site (in-house r3 A-TEST-301,
    // r4 A-TEST-401).
    var flag: u8 = 0;
    const io = control.inject.wrap(base, .{ .trip_at = 2, .trip_flag = &flag });
    var run = fixed_run;
    run.deadline = .{ .nanoseconds = std.math.maxInt(i64) };
    run.cancel = .{ .flag = &flag };

    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();
    _ = try wb.addSheet("Extra");
    try testing.expectError(error.RecalcRequiresReopen, wb.recalculate(a, io, run, .{}));
    try testing.expectEqual(@as(u8, 0), flag);
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
}

test "saveWithRecalc: saving over the source is the same transaction" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(src);

    {
        // §5.7.9's named case: the temp file lives in the destination's
        // directory and the rename replaces atomically, so the store may
        // publish over the very bytes it is still reading raw entries
        // from.
        var wb = try Workbook.open(a, io, src);
        defer wb.deinit();
        var r = try wb.saveWithRecalc(a, io, src, fixed_run, .{});
        defer r.deinit(a);
        try testing.expectEqual(@as(u32, 1), r.cells_written);
    }

    var reopened = try Workbook.open(a, io, src);
    defer reopened.deinit();
    try testing.expectEqualStrings("2", try cellCache(try reopened.sheet(0), "B1"));
}

// ─── done-when 7: the pre-M7 gate ────────────────────────────────

fn expectGateRefusal(f: Fixture) !void {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", f);
    defer a.free(src);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();

    const before = (try wb.store.part(sheet_part)).?.bytes;

    try testing.expectError(
        error.FormulaSpillPersistUnsupported,
        wb.recalculate(a, io, fixed_run, .{}),
    );
    // Zero mutation: no generation, and the part is the same *slice*, not
    // merely equal bytes.
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqual(before.ptr, (try wb.store.part(sheet_part)).?.bytes.ptr);

    // And the file transaction refuses in the same place, having written
    // nothing.
    try testing.expectError(
        error.FormulaSpillPersistUnsupported,
        wb.saveWithRecalc(a, io, out, fixed_run, .{}),
    );
    try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(io, out, .{}));
}

test "pre-M7 gate: a non-1x1 result refuses with zero mutation" {
    try expectGateRefusal(.{ .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
        "<c r=\"A1\"><f>{1,2}</f><v>999</v></c>" ++
        "</row></sheetData></worksheet>" });
}

/// A stored CSE over `A1:A2` with both caches stale — the shape M7b1
/// opens: every mutation is `<v>` on a `<c>` that exists.
const sheet_cse =
    "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData>" ++
    "<row r=\"1\"><c r=\"A1\"><f t=\"array\" ref=\"A1:A2\">SEQUENCE(2)</f><v>999</v></c></row>" ++
    "<row r=\"2\"><c r=\"A2\"><v>999</v></c></row>" ++
    "</sheetData></worksheet>";

test "M7b1: a legacy CSE persists — anchor and slave caches together, through the file transaction" {
    // The pre-M7 refusal this test replaces is now §5.8b's narrow: a
    // covered CSE is `<v>`+`t` on existing cells, no cm/vm byte
    // involved, and it commits.
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = sheet_cse });
    defer a.free(src);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    {
        var wb = try Workbook.open(a, io, src);
        defer wb.deinit();
        var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
        defer r.deinit(a);
        try testing.expectEqual(@as(u32, 2), r.cells_written);
    }

    var reopened = try Workbook.open(a, io, out);
    defer reopened.deinit();
    try testing.expectEqualStrings("1", try cellCache(try reopened.sheet(0), "A1"));
    try testing.expectEqualStrings("2", try cellCache(try reopened.sheet(0), "A2"));
    // The declared range survives byte-identically — the patcher never
    // addresses a byte inside `<f>` except the ref value, and a CSE's
    // ref does not move.
    const bytes = (try reopened.store.part(sheet_part)).?.bytes;
    try testing.expect(std.mem.indexOf(u8, bytes, "<f t=\"array\" ref=\"A1:A2\">SEQUENCE(2)</f>") != null);
}

test "M7b1: an injected rename failure after multi-cell staging leaves prior bytes intact" {
    // DONE-WHEN 5, file side: the M5b2 zero-mutation gates extended to
    // the multi-cell staging M7b1 opened — anchor plus slave staged,
    // failure injected at the commit point, destination and memory
    // both untouched.
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, base, dir, "in.xlsx", .{ .sheet = sheet_cse });
    defer a.free(src);
    const dest = try writeFixture(a, base, dir, "dest.xlsx", .{ .sheet = sheet_no_formula });
    defer a.free(dest);

    const before = try readAll(a, base, dest);
    defer a.free(before);

    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();

    const io = control.inject.wrap(base, .{ .fail_rename = true });
    try testing.expectError(error.AccessDenied, wb.saveWithRecalc(a, io, dest, fixed_run, .{}));

    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "A1"));
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "A2"));

    const after = try readAll(a, base, dest);
    defer a.free(after);
    try testing.expectEqualSlices(u8, before, after);
    try expectNoTempFiles(base, dir);
}

test "M7b1: an injected sync failure after multi-cell staging is pre-commit too" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const base = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, base, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, base, dir, "in.xlsx", .{ .sheet = sheet_cse });
    defer a.free(src);
    const dest = try std.fs.path.join(a, &.{ dir, "absent.xlsx" });
    defer a.free(dest);

    var wb = try Workbook.open(a, base, src);
    defer wb.deinit();

    const io = control.inject.wrap(base, .{ .fail_file_sync_at = 1 });
    try testing.expectError(error.InputOutput, wb.saveWithRecalc(a, io, dest, fixed_run, .{}));

    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "A1"));
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "A2"));
    try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(base, dest, .{}));
    try expectNoTempFiles(base, dir);
}

test "pre-M7 gate: a dynamic-array anchor refuses with zero mutation" {
    try expectGateRefusal(.{
        .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
            "<c r=\"A1\" cm=\"1\"><f t=\"array\" ref=\"A1\">1+1</f><v>999</v></c>" ++
            "</row></sheetData></worksheet>",
        .metadata = metadata_dynamic_array,
    });
}

test "pre-M7 gate: a spill the MODEL placed still refuses persistence (M7a regression)" {
    // M7a places tails in the model — this run's SEQUENCE(3) spills
    // A1:A3 before staging is reached — and §5.8b's approved mutation
    // set is still M7b1's: the persist half stays closed, with zero
    // mutation, exactly as before placement existed.
    try expectGateRefusal(.{
        .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
            "<c r=\"A1\" cm=\"1\"><f>SEQUENCE(3)</f><v>0</v></c>" ++
            "</row></sheetData></worksheet>",
        .metadata = metadata_dynamic_array,
    });
}

// ─── §9.1 M10r: the in-place-publication verification matrix ─────
//
// `prepare` is the ONE caller that turns in-place publication on
// (`model.publish_in_place`), so these are the only tests that can see
// it. The axes are goal_codex §8's matrix; cancellation, spill arrays
// and the refusal paths are covered by their own sections above and are
// not restated here.

test "M10r: in-place publication over an openBuffer workbook" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);
    const raw = try readAll(a, io, path);
    defer a.free(raw);

    // The buffer path keeps a backing-owned copy of the archive
    // (`store.zig:238`), so it is a different ownership story from the
    // file-backed one and worth its own run.
    var wb = try Workbook.openBuffer(a, io, raw);
    defer wb.deinit();

    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);
    try testing.expectEqual(@as(u32, 1), report.cells_written);
    try testing.expectEqualStrings("2", try cellCache(try wb.sheet(0), "B1"));
}

test "M10r: in-place publication under an already-parsed Worksheet" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();

    // A parsed view alive across the run: it reads the OLD bytes until
    // the swap, and the swap has to reach it.
    const before = try (try wb.sheet(0)).ensureParsed();
    try testing.expect(before.rows.len > 0);

    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);
    try testing.expectEqualStrings("2", try cellCache(try wb.sheet(0), "B1"));
}

test "M10r: in-place publication through a §5.6e dynamic rebuild" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    // `INDIRECT` reaches a cell no static walk finds, so the outer loop
    // rebuilds — and the rebuild reads the model *after* publications,
    // which is the case in-place publication has to survive.
    const path = try writeFixture(a, io, dir, "in.xlsx", .{
        .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
            "<c r=\"A1\"><v>4</v></c>" ++
            "<c r=\"B1\"><f>INDIRECT(\"A1\")+1</f><v>999</v></c>" ++
            "<c r=\"C1\"><f>B1*2</f><v>999</v></c>" ++
            "</row></sheetData></worksheet>",
    });
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();

    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);
    try testing.expectEqual(@as(u32, 2), report.cells_written);
    try testing.expectEqualStrings("5", try cellCache(try wb.sheet(0), "B1"));
    try testing.expectEqualStrings("10", try cellCache(try wb.sheet(0), "C1"));
}

test "M10r: in-place publication through an iterative cycle" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    // §5.6c iteration republishes the same coordinate pass after pass —
    // the one shape where in-place overwrites a record it wrote itself.
    // `(A1+1)/2` converges on 1.
    const path = try writeFixture(a, io, dir, "in.xlsx", .{
        .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
            "<c r=\"A1\"><f>(A1+1)/2</f><v>0</v></c>" ++
            "</row></sheetData></worksheet>",
        .calc_pr = "<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"60\" iterateDelta=\"0.0001\"/>",
    });
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();

    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);
    try testing.expectEqual(@as(u32, 1), report.cells_written);
    const got = try std.fmt.parseFloat(f64, try cellCache(try wb.sheet(0), "A1"));
    try testing.expect(@abs(got - 1.0) < 0.001);
}

test "M10s: the seed table reads the cached number back out of the value" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    // §9.1 M10s dropped `CacheState`'s f64 from the model's `Cell` and
    // recovers it from `v`. Every iterative fixture already in the suite
    // seeds from `<v>0</v>`, which cannot witness that: the seed table
    // sends `.absent` to zero as well, so a cut that lost the payload
    // entirely would still pass them.
    //
    // `A1=A1` converges on its seed in one pass and reports it — the
    // only cycle whose *result* is the cached number rather than a
    // fixed point independent of it. Seeded from the cache it is 42;
    // seeded from a lost payload it is 0.
    const path = try writeFixture(a, io, dir, "in.xlsx", .{
        .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
            "<c r=\"A1\"><f>A1</f><v>42</v></c>" ++
            "</row></sheetData></worksheet>",
        .calc_pr = "<calcPr calcId=\"191029\" iterate=\"1\" iterateCount=\"60\" iterateDelta=\"0.0001\"/>",
    });
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();

    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);
    const got = try std.fmt.parseFloat(f64, try cellCache(try wb.sheet(0), "A1"));
    try testing.expectEqual(@as(f64, 42), got);
}

test "M10r: in-place publication under a zero-retention limit" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();

    // A zero ceiling refuses at the transaction gate — *after* the drive
    // has published every cell in place. That is the axis worth testing:
    // the run mutated a model it can no longer un-mutate, and the
    // workbook still has to read exactly as it did before. Candidate
    // discard is what makes that true, and `retractResult`'s assertion
    // is what would have caught the other arrangement.
    try testing.expectError(
        error.FormulaLimitExceeded,
        wb.recalculate(a, io, fixed_run, .{ .max_retained_generations = 0 }),
    );
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));

    // …and the same workbook still recalculates correctly afterwards,
    // so the refused run left nothing behind that a later one inherits.
    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);
    try testing.expectEqual(@as(u32, 1), report.cells_written);
    try testing.expectEqualStrings("2", try cellCache(try wb.sheet(0), "B1"));
}

// ─── the logical-view gate ───────────────────────────────────────

test "logical-view gate: a sheet with staged appends refuses before the model" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(src);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();

    var ws = try wb.sheet(0);
    try ws.appendRows(&.{&.{.{ .number = 7 }}});

    try testing.expectError(
        error.SheetHasUnsavedAppends,
        wb.recalculate(a, io, fixed_run, .{}),
    );
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
}

test "logical-view gate: a staged delta is modeled, not refused" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(src);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();

    var ws = try wb.sheet(0);
    try ws.setCell("A1", .{ .number = 41 });

    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);
    // The delta is the second layer of the logical view, so `B1=A1+1`
    // sees 41 rather than the 1 the part stores.
    try testing.expectEqualStrings("42", try cellCache(try wb.sheet(0), "B1"));
}

// ─── the embedding-staleness preflight ───────────────────────────

test "recalc guard: an added sheet or a moved row refuses recalculate before the graph is built and saveWithRecalc before the rename — memory and the destination untouched; the documented order lands both" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const ordered = try std.fs.path.join(a, &.{ dir, "ordered.xlsx" });
    defer a.free(ordered);

    {
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        _ = try wb.addSheet("Extra");
        try testing.expectError(error.RecalcRequiresReopen, wb.recalculate(a, io, fixed_run, .{}));
        try testing.expectError(error.RecalcRequiresReopen, wb.saveWithRecalc(a, io, out, fixed_run, .{}));
        try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(io, out, .{}));
        try testing.expectEqual(@as(u32, 2), wb.sheetCount());
        try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
        try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
    }
    {
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        try wb.insertRow(0, 1);
        try testing.expectError(error.RecalcRequiresReopen, wb.recalculate(a, io, fixed_run, .{}));
        try testing.expectError(error.RecalcRequiresReopen, wb.saveWithRecalc(a, io, out, fixed_run, .{}));
        try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(io, out, .{}));
    }
    {
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        var r = try wb.recalculate(a, io, fixed_run, .{});
        r.deinit(a);
        _ = try wb.addSheet("Extra");
        try wb.save(io, ordered);
    }
    var wb = try Workbook.open(a, io, ordered);
    defer wb.deinit();
    try testing.expectEqual(@as(u32, 2), wb.sheetCount());
    try testing.expectEqualStrings("2", try cellCache(try wb.sheet(0), "B1"));
}

// ─── the save-plan fold (2026-09-11) ─────────────────────────────

/// A staged write and a staged name — the state every fold pin below
/// starts from.
fn stageBoth(wb: *Workbook) !void {
    try (try wb.sheet(0)).setCell("A1", .{ .number = 41 });
    try wb.addDefinedName("Total", "Sheet1!$A$1", .{});
    // The styles plan and a cell style ride the same fold (S3d slice 1;
    // in-house r14 A-PIN-1406: the allocation sweeps stage them too).
    const idx = try wb.addStyle(.{ .font_bold = true });
    try (try wb.sheet(0)).setCellStyle("A1", idx);
}

fn hasDefinedName(wb: *const Workbook, name: []const u8) bool {
    for (wb.workbook.defined_names) |dn| {
        if (std.mem.eql(u8, dn.name, name)) return true;
    }
    return false;
}

test "save-plan fold: saveWithRecalc carries a staged cell write and a staged defined name on both arms — the file is the plain save plus the recalc, byte-identical to recalculate then save; the plans drained at the swap, the live views agreeing with the file" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const ordered = try std.fs.path.join(a, &.{ dir, "ordered.xlsx" });
    defer a.free(ordered);

    // Both arms, over a workbook with and without `<calcPr>`: the fold
    // splices the names BEFORE the calc-state patch where the documented
    // order splices them after a created `<calcPr>` — the two must
    // commute (in-house fold r1 B-DOC-103).
    // The third shape has no `<calcPr>` but a successor of it, so a
    // created `<calcPr>` and the names block must both land before it
    // (in-house fold r2 B-REL-203); the fourth nests an `<extLst>`
    // inside a book view ahead of `<sheets>`, which is not the anchor
    // (r3 A-REL-301).
    const Shape = struct { sheet: []const u8, calc_pr: []const u8, pre_sheets: []const u8 = "" };
    for ([_]Shape{
        .{ .sheet = sheet_stale, .calc_pr = "<calcPr calcId=\"191029\"/>" },
        .{ .sheet = sheet_no_formula, .calc_pr = "<calcPr calcId=\"191029\"/>" },
        .{ .sheet = sheet_stale, .calc_pr = "" },
        .{ .sheet = sheet_no_formula, .calc_pr = "" },
        .{ .sheet = sheet_stale, .calc_pr = "<extLst/>" },
        .{ .sheet = sheet_no_formula, .calc_pr = "<extLst/>" },
        .{ .sheet = sheet_stale, .calc_pr = "", .pre_sheets = "<bookViews><workbookView><extLst/></workbookView></bookViews>" },
        .{ .sheet = sheet_no_formula, .calc_pr = "", .pre_sheets = "<bookViews><workbookView><extLst/></workbookView></bookViews>" },
    }) |shape| {
        const sheet = shape.sheet;
        const stale = sheet.ptr == sheet_stale.ptr;
        const path = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = sheet, .calc_pr = shape.calc_pr, .pre_sheets = shape.pre_sheets });
        defer a.free(path);
        {
            var wb = try Workbook.open(a, io, path);
            defer wb.deinit();
            // Parsed before the transaction, so the swap has a view to
            // replace — one left as it was would answer the old bytes.
            _ = try (try wb.sheet(0)).ensureParsed();
            try stageBoth(&wb);
            // A shared string too, so the identity crosses the table's
            // creation (in-house fold r2 A-TEST-204).
            try (try wb.sheet(0)).setCell("C1", .{ .shared_string = "hello" });
            var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
            r.deinit(a);
            // Drained: the plans are in the live generation's parts.
            try testing.expectEqual(@as(usize, 0), (try wb.sheet(0)).deltas.count());
            try testing.expectEqual(@as(usize, 0), wb.workbook_xml_plan.defined_names.items.len);
            try testing.expectEqualStrings("41", try cellCache(try wb.sheet(0), "A1"));
            try testing.expectEqualStrings(if (stale) "42" else "999", try cellCache(try wb.sheet(0), "B1"));
            try testing.expect(hasDefinedName(&wb, "Total"));
            // What either arm materialized is a save's install: the
            // next transaction hears the guard (the candidate arm keeps
            // the fold's installs above the baseline; the plain arm
            // applied the plans to the live store).
            try testing.expectError(error.RecalcRequiresReopen, wb.requireGenerationUnmodified());
            try testing.expectError(error.RecalcRequiresReopen, wb.markRecalcOnLoad());
        }
        {
            var reopened = try Workbook.open(a, io, out);
            defer reopened.deinit();
            try testing.expectEqualStrings("41", try cellCache(try reopened.sheet(0), "A1"));
            try testing.expectEqualStrings(if (stale) "42" else "999", try cellCache(try reopened.sheet(0), "B1"));
            try testing.expectEqualStrings("0", try cellCache(try reopened.sheet(0), "C1"));
            try testing.expect(hasDefinedName(&reopened, "Total"));
            const wb_xml = ((try reopened.store.part("xl/workbook.xml")) orelse return error.TestUnexpectedResult).bytes;
            const names_at = std.mem.indexOf(u8, wb_xml, "<definedNames>") orelse return error.TestUnexpectedResult;
            const sheets_end = std.mem.indexOf(u8, wb_xml, "</sheets>") orelse return error.TestUnexpectedResult;
            try testing.expect(names_at > sheets_end);
            if (std.mem.lastIndexOf(u8, wb_xml, "<extLst")) |ext_at| {
                if (ext_at > sheets_end) try testing.expect(names_at < ext_at);
            }
            if (std.mem.indexOf(u8, wb_xml, "<calcPr")) |calc_at| try testing.expect(names_at < calc_at);
        }
        // The documented order, byte for byte — and the in-memory
        // transaction leaves the plans staged for the save after it.
        {
            var wb = try Workbook.open(a, io, path);
            defer wb.deinit();
            try stageBoth(&wb);
            try (try wb.sheet(0)).setCell("C1", .{ .shared_string = "hello" });
            var r = try wb.recalculate(a, io, fixed_run, .{});
            r.deinit(a);
            try testing.expectEqual(@as(usize, 2), (try wb.sheet(0)).deltas.count());
            try testing.expectEqual(@as(usize, 1), wb.workbook_xml_plan.defined_names.items.len);
            try wb.save(io, ordered);
        }
        const folded = try readAll(a, io, out);
        defer a.free(folded);
        const by_order = try readAll(a, io, ordered);
        defer a.free(by_order);
        try testing.expectEqualSlices(u8, by_order, folded);
    }
}

test "save-plan fold: a transaction after one that carried plans refuses — a shared string the fold added would dangle from the next candidate's table; a transaction after one that carried nothing stays legal" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const first = try std.fs.path.join(a, &.{ dir, "first.xlsx" });
    defer a.free(first);
    const second = try std.fs.path.join(a, &.{ dir, "second.xlsx" });
    defer a.free(second);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);

    {
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        try (try wb.sheet(0)).setCell("C1", .{ .shared_string = "hello" });
        var r = try wb.saveWithRecalc(a, io, first, fixed_run, .{});
        r.deinit(a);
        try testing.expect(wb.store.installs > wb.generation_installs);
        try testing.expectError(error.RecalcRequiresReopen, wb.saveWithRecalc(a, io, second, fixed_run, .{}));
        try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(io, second, .{}));
        try testing.expectError(error.RecalcRequiresReopen, wb.recalculate(a, io, fixed_run, .{}));
        try testing.expectError(error.RecalcRequiresReopen, wb.markRecalcOnLoad());
    }
    {
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        var r = try wb.saveWithRecalc(a, io, first, fixed_run, .{});
        r.deinit(a);
        try testing.expectEqual(wb.generation_installs, wb.store.installs);
        var r2 = try wb.saveWithRecalc(a, io, second, fixed_run, .{});
        r2.deinit(a);
    }
}

test "measured, recorded: recalculate then saveWithRecalc in one open — the file transaction is admitted (the in-memory one carried nothing) and its candidate, the archive as opened, carries neither the first run's patch nor a second edit for it" {
    // The candidate-over-the-live-generation follow-up (§22): the
    // second run finds B1 fresh in the live bytes, stages no edit, and
    // the candidate's archive bytes still say 999. Recorded as the
    // outcome it IS, so the fix updates this pin (in-house fold r2
    // A-SEM-202).
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();
    try (try wb.sheet(0)).setCell("A1", .{ .number = 41 });
    var r = try wb.recalculate(a, io, fixed_run, .{});
    r.deinit(a);
    try testing.expectEqualStrings("42", try cellCache(try wb.sheet(0), "B1"));
    var r2 = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
    defer r2.deinit(a);
    try testing.expectEqual(@as(u32, 0), r2.sheets_patched);
    var reopened = try Workbook.open(a, io, out);
    defer reopened.deinit();
    try testing.expectEqualStrings("41", try cellCache(try reopened.sheet(0), "A1"));
    try testing.expectEqualStrings("999", try cellCache(try reopened.sheet(0), "B1"));
}

test "save-plan fold: a workbook whose calc state the reader refuses keeps the names splice's `<calcPr` anchor — the plain save places the block before it; the file transaction refuses the calc state before either arm" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const saved = try std.fs.path.join(a, &.{ dir, "saved.xlsx" });
    defer a.free(saved);
    // `fullPrecision="0"` refuses through all of v1 (§5.4c): the reader
    // has no slot to offer, and the splice must not fall past the
    // element to `</workbook>` (in-house fold r4 A-REL-401).
    const path = try writeFixture(a, io, dir, "in.xlsx", .{
        .sheet = sheet_no_formula,
        .calc_pr = "<calcPr calcId=\"191029\" fullPrecision=\"0\"/>",
    });
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();
    try wb.addDefinedName("Total", "Sheet1!$A$1", .{});
    // The model build reads the calc state ahead of the no-formula
    // decision, so the transaction refuses it whole — the name stays
    // staged, the destination absent.
    try testing.expectError(error.FormulaPrecisionAsDisplayed, wb.saveWithRecalc(a, io, out, fixed_run, .{}));
    try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(io, out, .{}));
    try testing.expectEqual(@as(usize, 1), wb.workbook_xml_plan.defined_names.items.len);
    try wb.save(io, saved);
    var reopened = try Workbook.open(a, io, saved);
    defer reopened.deinit();
    const wb_xml = ((try reopened.store.part("xl/workbook.xml")) orelse return error.TestUnexpectedResult).bytes;
    const names_at = std.mem.indexOf(u8, wb_xml, "<definedNames>") orelse return error.TestUnexpectedResult;
    const calc_at = std.mem.indexOf(u8, wb_xml, "<calcPr") orelse return error.TestUnexpectedResult;
    try testing.expect(names_at < calc_at);
    try testing.expect(std.mem.indexOf(u8, wb_xml, "fullPrecision=\"0\"") != null);
}

test "save-plan fold: a shared-string write over a workbook without a table lands the table, its relationship and its content type in the file on both arms, an inline string beside it" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    for ([_][]const u8{ sheet_stale, sheet_no_formula }) |sheet| {
        const path = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = sheet });
        defer a.free(path);
        {
            var wb = try Workbook.open(a, io, path);
            defer wb.deinit();
            try testing.expect((try wb.sst()) == null);
            try (try wb.sheet(0)).setCell("C1", .{ .shared_string = "hello" });
            try (try wb.sheet(0)).setCell("D1", .{ .string = "inline" });
            var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
            r.deinit(a);
        }
        var reopened = try Workbook.open(a, io, out);
        defer reopened.deinit();
        const sst = (try reopened.sst()) orelse return error.TestUnexpectedResult;
        try testing.expectEqual(@as(usize, 1), sst.entries.len);
        const sheet_bytes = ((try reopened.store.part(sheet_part)) orelse return error.TestUnexpectedResult).bytes;
        try testing.expect(std.mem.indexOf(u8, sheet_bytes, "<c r=\"C1\" t=\"s\"><v>0</v></c>") != null);
        try testing.expect(std.mem.indexOf(u8, sheet_bytes, ">inline<") != null);
        const rels = ((try reopened.store.part("xl/_rels/workbook.xml.rels")) orelse return error.TestUnexpectedResult).bytes;
        try testing.expect(std.mem.indexOf(u8, rels, "sharedStrings.xml") != null);
        const types = ((try reopened.store.part("[Content_Types].xml")) orelse return error.TestUnexpectedResult).bytes;
        try testing.expect(std.mem.indexOf(u8, types, "sharedStrings") != null);
        if (sheet.ptr == sheet_stale.ptr) {
            try testing.expectEqualStrings("2", try cellCache(try reopened.sheet(0), "B1"));
        }
    }
}

test "save-plan fold: a mark-only candidate carries the plans too — the write and the name in the file beside the mark, the cache as it was, the live view rebuilt over the folded part" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const unregistered = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
        "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>NOSUCHFN(A1)</f><v>999</v></c>" ++
        "</row></sheetData></worksheet>";
    const src = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = unregistered });
    defer a.free(src);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();
    _ = try (try wb.sheet(0)).ensureParsed();
    try (try wb.sheet(0)).setCell("C1", .{ .number = 5 });
    try wb.addDefinedName("Total", "Sheet1!$A$1", .{});
    var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{ .on_unsupported = .keep_stale_and_mark });
    defer r.deinit(a);
    try testing.expect(r.kept_stale);
    try testing.expectEqual(@as(usize, 0), (try wb.sheet(0)).deltas.count());
    try testing.expectEqual(@as(usize, 0), wb.workbook_xml_plan.defined_names.items.len);
    try testing.expectEqualStrings("5", try cellCache(try wb.sheet(0), "C1"));
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
    try testing.expect(hasDefinedName(&wb, "Total"));

    var reopened = try Workbook.open(a, io, out);
    defer reopened.deinit();
    try testing.expectEqualStrings("5", try cellCache(try reopened.sheet(0), "C1"));
    try testing.expectEqualStrings("999", try cellCache(try reopened.sheet(0), "B1"));
    try testing.expect(hasDefinedName(&reopened, "Total"));
    const wb_part = (try reopened.store.part("xl/workbook.xml")) orelse return error.TestUnexpectedResult;
    try testing.expect(std.mem.indexOf(u8, wb_part.bytes, "fullCalcOnLoad=\"1\"") != null);
}

test "save-plan fold: a staged write inside a pivot source takes the refresh marker alone — the definition marked in the file, its records as they were, the write and the recalc landed, a shared string extending the table" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try std.fs.path.join(a, &.{ dir, "pivot.xlsx" });
    defer a.free(path);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    try pivots_mod.fixture.write(a, io, path, .sheet_ref);
    // A formula outside the cache's source, so the run builds a
    // candidate.
    try pivots_mod.fixture.patchPart(
        a,
        io,
        path,
        "xl/worksheets/sheet2.xml",
        "<c r=\"A1\" t=\"s\"><v>5</v></c></row>",
        "<c r=\"A1\" t=\"s\"><v>5</v></c><c r=\"B1\"><f>1+1</f><v>0</v></c></row>",
    );
    const records_part = "xl/pivotCache/pivotCacheRecords1.xml";
    const records_before = blk: {
        var s = try PartStore.open(a, io, path);
        defer s.deinit();
        const rp = (try s.part(records_part)) orelse return error.TestUnexpectedResult;
        break :blk try a.dupe(u8, rp.bytes);
    };
    defer a.free(records_before);

    {
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        try (try wb.sheet(0)).setCell("B2", .{ .number = 30 });
        try (try wb.sheet(0)).setCell("A2", .{ .shared_string = "North" });
        var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
        r.deinit(a);
    }
    var reopened = try Workbook.open(a, io, out);
    defer reopened.deinit();
    const def = (try reopened.store.part("xl/pivotCache/pivotCacheDefinition1.xml")) orelse return error.TestUnexpectedResult;
    try testing.expect(std.mem.indexOf(u8, def.bytes, "refreshOnLoad=\"1\"") != null);
    const records = (try reopened.store.part(records_part)) orelse return error.TestUnexpectedResult;
    try testing.expectEqualSlices(u8, records_before, records.bytes);
    try testing.expectEqualStrings("30", try cellCache(try reopened.sheet(0), "B2"));
    const sst = (try reopened.sst()) orelse return error.TestUnexpectedResult;
    try testing.expectEqual(@as(usize, 7), sst.entries.len);
    try testing.expectEqualStrings("6", try cellCache(try reopened.sheet(0), "A2"));
    try testing.expectEqualStrings("2", try cellCache(try reopened.sheet(1), "B1"));
}

test "save-plan fold: the exported prepare and recalculate carry the run alone — an abandoned candidate and an in-memory swap both leave the write staged, the live view answering the old bytes" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);

    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();
    try (try wb.sheet(0)).setCell("A1", .{ .number = 41 });
    // A style registered and staged rides along: an abandoned
    // candidate and the in-memory swap both leave it staged (r15
    // A-PIN-1503).
    try (try wb.sheet(0)).setCellStyle("A1", try wb.addStyle(.{ .font_bold = true }));
    for (0..2) |pass| {
        var prepared = try prepare(&wb, a, io, fixed_run, .{});
        switch (prepared) {
            .ok => |*c| {
                if (pass == 0) {
                    c.abandon();
                } else {
                    c.swap(&wb);
                    var report = c.takeReport();
                    report.deinit(a);
                }
            },
            else => return error.TestUnexpectedResult,
        }
        try testing.expectEqual(@as(usize, 1), (try wb.sheet(0)).deltas.count());
        try testing.expect(wb.styles_plan.hasWork());
        try testing.expectEqual(@as(usize, 1), (try wb.sheet(0)).cell_styles.count());
    }
    // The run modeled the write (B1 = A1 + 1 over the staged 41) and
    // materialized none of it.
    try testing.expectEqualStrings("42", try cellCache(try wb.sheet(0), "B1"));
    try testing.expectEqualStrings("1", try cellCache(try wb.sheet(0), "A1"));
}

/// One fold over a fresh candidate, every allocation on `a`. Returns
/// the error `checkAllAllocationFailures` needs to see, but not before
/// proving the workbook it failed on still holds its plans, its live
/// store untouched.
fn foldPassUnderFailure(a: Allocator, io: std.Io, path: []const u8) !void {
    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();
    try stageBoth(&wb);
    try (try wb.sheet(0)).setCell("C1", .{ .shared_string = "hello" });
    const installs = wb.store.installs;
    var next = try wb.store.nextGeneration();
    defer next.deinit();
    wb.foldSavePlansInto(&next) catch |e| {
        try testing.expectEqual(@as(usize, 2), (try wb.sheet(0)).deltas.count());
        try testing.expectEqual(@as(usize, 1), wb.workbook_xml_plan.defined_names.items.len);
        // The styles plan and the cell style survive the failure too
        // (in-house S3d slice 1 r15 A-PIN-1503).
        try testing.expect(wb.styles_plan.hasWork());
        try testing.expectEqual(@as(usize, 1), (try wb.sheet(0)).cell_styles.count());
        try testing.expectEqual(installs, wb.store.installs);
        try testing.expectEqualStrings("1", try cellCache(try wb.sheet(0), "A1"));
        return e;
    };
    try testing.expectEqual(installs, wb.store.installs);
    try testing.expectEqual(@as(usize, 2), (try wb.sheet(0)).deltas.count());
    try testing.expect(wb.hasStagedStyleWork());
    const folded = (try next.part(sheet_part)) orelse return error.TestUnexpectedResult;
    try testing.expect(std.mem.indexOf(u8, folded.bytes, "<c r=\"A1\" s=\"1\"><v>41</v></c>") != null);
}

/// The fold over the pivot fixture — a table to extend, a cache to
/// mark — every allocation on `a`.
fn foldPivotPassUnderFailure(a: Allocator, io: std.Io, path: []const u8) !void {
    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();
    try (try wb.sheet(0)).setCell("B2", .{ .number = 30 });
    try (try wb.sheet(0)).setCell("A2", .{ .shared_string = "North" });
    const installs = wb.store.installs;
    var next = try wb.store.nextGeneration();
    defer next.deinit();
    wb.foldSavePlansInto(&next) catch |e| {
        try testing.expectEqual(@as(usize, 2), (try wb.sheet(0)).deltas.count());
        try testing.expectEqual(installs, wb.store.installs);
        return e;
    };
    try testing.expectEqual(installs, wb.store.installs);
    const def = (try next.part("xl/pivotCache/pivotCacheDefinition1.xml")) orelse return error.TestUnexpectedResult;
    try testing.expect(std.mem.indexOf(u8, def.bytes, "refreshOnLoad=\"1\"") != null);
    const sst = (try next.part("xl/sharedStrings.xml")) orelse return error.TestUnexpectedResult;
    try testing.expect(std.mem.indexOf(u8, sst.bytes, ">North<") != null);
}

test "save-plan fold: every allocation failure inside the fold over a pivot workbook with a table leaves the plans staged and the live store untouched" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try std.fs.path.join(a, &.{ dir, "pivot.xlsx" });
    defer a.free(path);
    try pivots_mod.fixture.write(a, io, path, .sheet_ref);
    try testing.checkAllAllocationFailures(a, foldPivotPassUnderFailure, .{ io, path });
}

test "save-plan fold: every allocation failure inside the fold leaves the plans staged and the live store untouched" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);
    try testing.checkAllAllocationFailures(a, foldPassUnderFailure, .{ io, path });
}

/// One file transaction over a write and a name, every allocation on
/// `a`. A failure anywhere before the rename leaves the plans staged,
/// the destination absent, no temp file behind and the generation
/// unmoved.
fn transactionPassUnderFailure(a: Allocator, io: std.Io, path: []const u8, out: []const u8, dir: []const u8) !void {
    std.Io.Dir.cwd().deleteFile(io, out) catch {};
    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();
    try stageBoth(&wb);
    var r = wb.saveWithRecalc(a, io, out, fixed_run, .{}) catch |e| {
        try testing.expectEqual(@as(usize, 1), (try wb.sheet(0)).deltas.count());
        try testing.expectEqual(@as(usize, 1), wb.workbook_xml_plan.defined_names.items.len);
        try testing.expect(wb.styles_plan.hasWork());
        try testing.expectEqual(@as(usize, 1), (try wb.sheet(0)).cell_styles.count());
        try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
        try testing.expectEqual(wb.generation_installs, wb.store.installs);
        try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(io, out, .{}));
        try expectNoTempFiles(io, dir);
        return e;
    };
    r.deinit(a);
    try testing.expectEqual(@as(usize, 0), (try wb.sheet(0)).deltas.count());
    try testing.expectEqual(@as(usize, 0), wb.workbook_xml_plan.defined_names.items.len);
    try testing.expect(!wb.hasStagedStyleWork());
}

test "save-plan fold: every allocation failure before the rename leaves the write and the name staged, the destination absent and the generation unmoved" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(path);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    try testing.checkAllAllocationFailures(a, transactionPassUnderFailure, .{ io, path, out, dir });
}

test "saveWithRecalc: the run's own verdicts come first — a token already up over a staged cell is Cancelled, a bad limit is FormulaLimitExceeded, the write staged through both and landed by the run after them" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{});
    defer a.free(src);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();
    try (try wb.sheet(0)).setCell("A1", .{ .number = 41 });

    var flag: u8 = 1;
    var run = fixed_run;
    run.cancel = .{ .flag = &flag };
    try testing.expectError(error.Cancelled, wb.saveWithRecalc(a, io, out, run, .{}));

    var bad = fixed_run;
    bad.limits.max_matrix_cells = 0;
    try testing.expectError(error.FormulaLimitExceeded, wb.saveWithRecalc(a, io, out, bad, .{}));
    try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(io, out, .{}));
    try testing.expectEqual(@as(usize, 1), (try wb.sheet(0)).deltas.count());

    var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
    r.deinit(a);
    try testing.expectEqual(@as(usize, 0), (try wb.sheet(0)).deltas.count());
    var reopened = try Workbook.open(a, io, out);
    defer reopened.deinit();
    try testing.expectEqualStrings("41", try cellCache(try reopened.sheet(0), "A1"));
    try testing.expectEqualStrings("42", try cellCache(try reopened.sheet(0), "B1"));
}

test "recalc guard: staged state over an installed-into generation hears the generation's verdict — a write plus an added sheet on the file path, appended rows plus an added sheet on the in-memory path" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const path = try writeFixture(a, io, dir, "both.xlsx", .{});
    defer a.free(path);
    var wb = try Workbook.open(a, io, path);
    defer wb.deinit();
    try (try wb.sheet(0)).setCell("A1", .{ .number = 41 });
    _ = try wb.addSheet("Extra");
    try testing.expectError(error.RecalcRequiresReopen, wb.saveWithRecalc(a, io, out, fixed_run, .{}));
    try testing.expectError(error.FileNotFound, std.Io.Dir.cwd().access(io, out, .{}));
    try testing.expectEqual(@as(usize, 1), (try wb.sheet(0)).deltas.count());
    var wb2 = try Workbook.open(a, io, path);
    defer wb2.deinit();
    try (try wb2.sheet(0)).appendRows(&.{&.{.{ .number = 7 }}});
    _ = try wb2.addSheet("Extra");
    try testing.expectError(error.RecalcRequiresReopen, wb2.recalculate(a, io, fixed_run, .{}));
}

test "recalc guard: a workbook with nothing to recalculate builds no candidate — the mark refuses over an added sheet, recalculate is a no-op and saveWithRecalc is the plain save that carries it" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const path = try writeFixture(a, io, dir, "plain.xlsx", .{ .sheet = sheet_no_formula });
    defer a.free(path);
    const out = try std.fs.path.join(a, &.{ dir, "plain_out.xlsx" });
    defer a.free(out);

    {
        var wb = try Workbook.open(a, io, path);
        defer wb.deinit();
        _ = try wb.addSheet("Extra");
        try testing.expectError(error.RecalcRequiresReopen, wb.markRecalcOnLoad());
        var r = try wb.recalculate(a, io, fixed_run, .{});
        r.deinit(a);
        try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
        var s = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
        s.deinit(a);
    }
    var wb = try Workbook.open(a, io, out);
    defer wb.deinit();
    try testing.expectEqual(@as(u32, 2), wb.sheetCount());
}

test "embedding preflight: a staged cell inside a coverage refuses" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const src = try writeFixture(a, io, dir, "in.xlsx", .{ .embeddings = true });
    defer a.free(src);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();

    const before = (try wb.store.part(sheet_part)).?.bytes;
    try testing.expectError(
        error.FormulaStaleEmbeddings,
        wb.recalculate(a, io, fixed_run, .{}),
    );
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqual(before.ptr, (try wb.store.part(sheet_part)).?.bytes.ptr);
}

test "embedding preflight: a recalc that changes no byte is not stale" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    // Same coverage, but the cache already agrees with the formula: the
    // patch produces no edit, so no hash can have gone stale. This is
    // what makes recalculating an embedded workbook twice legal.
    const src = try writeFixture(a, io, dir, "in.xlsx", .{
        .embeddings = true,
        .sheet = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
            "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>2</v></c>" ++
            "</row></sheetData></worksheet>",
    });
    defer a.free(src);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();
    var report = try wb.recalculate(a, io, fixed_run, .{});
    defer report.deinit(a);
    try testing.expectEqual(@as(u32, 0), report.cells_written);
}

// ─── §5.7.7's policy, through the pipeline ───────────────────────

test "refusal: an unsupported function refuses, and mark-only marks instead" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const unregistered = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
        "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>NOSUCHFN(A1)</f><v>999</v></c>" ++
        "</row></sheetData></worksheet>";
    const src = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = unregistered });
    defer a.free(src);

    {
        var wb = try Workbook.open(a, io, src);
        defer wb.deinit();
        try testing.expectError(
            error.FormulaUnsupportedFunction,
            wb.recalculate(a, io, fixed_run, .{}),
        );
        try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    }
    {
        var wb = try Workbook.open(a, io, src);
        defer wb.deinit();
        var report = try wb.recalculate(a, io, fixed_run, .{
            .on_unsupported = .keep_stale_and_mark,
        });
        defer report.deinit(a);
        // §5.7.7's mark-only path: the caches stay as they were and the
        // file asks the next consumer to calculate them.
        try testing.expect(report.kept_stale);
        try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
        const part = (try wb.store.part("xl/workbook.xml")).?;
        try testing.expect(std.mem.indexOf(u8, part.bytes, "fullCalcOnLoad=\"1\"") != null);
    }
}

test "refusal_out: the census crosses the seam with the refusing cell" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const unregistered = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
        "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>NOSUCHFN(A1)</f><v>999</v></c>" ++
        "</row></sheetData></worksheet>";
    const src = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = unregistered });
    defer a.free(src);

    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();

    // The M9a2 seam (decision M9a1-4): the same refusal, but the caller
    // supplied a slot, so the refusing cell arrives instead of dying
    // inside the pipeline. B1 is row 1, col 1 (0-based).
    var refusal: recalc_txn.Refusal = undefined;
    try testing.expectError(
        error.FormulaUnsupportedFunction,
        wb.recalculate(a, io, fixed_run, .{ .refusal_out = &refusal }),
    );
    defer refusal.deinit(a);
    try testing.expectEqual(recalc_txn.Refusal.Reason.unsupported_construct, refusal.reason);
    try testing.expectEqual(@as(usize, 1), refusal.census.len);
    try testing.expectEqual(engine.decode.PlaneTwo.FormulaUnsupportedFunction, refusal.census[0].plane);
    try testing.expectEqual(@as(u32, 0), refusal.census[0].sheet);
    try testing.expectEqual(@as(u32, 1), refusal.census[0].row);
    try testing.expectEqual(@as(u32, 1), refusal.census[0].col);
    try testing.expect(!refusal.census_truncated);
    // And the workbook is untouched, refusal_out or not.
    try testing.expectEqual(@as(usize, 0), wb.retained.items.len);
    try testing.expectEqualStrings("999", try cellCache(try wb.sheet(0), "B1"));
}

test "S3d slice 1: saveWithRecalc carries the styles plan and the cell styles on both arms — the part extended, or created with its relationship, in the file; byte-identical to recalculate then save; drained at the swap, the base re-read; the next transaction hears the guard" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const ordered = try std.fs.path.join(a, &.{ dir, "ordered.xlsx" });
    defer a.free(ordered);

    const two_xfs = "<styleSheet xmlns=\"" ++ ns_main ++ "\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" ++
        "<cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"2\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs></styleSheet>";
    const Shape = struct { sheet: []const u8, styles: ?[]const u8, expect_idx: u32 };
    for ([_]Shape{
        .{ .sheet = sheet_stale, .styles = two_xfs, .expect_idx = 2 },
        .{ .sheet = sheet_no_formula, .styles = two_xfs, .expect_idx = 2 },
        .{ .sheet = sheet_stale, .styles = null, .expect_idx = 1 },
        .{ .sheet = sheet_no_formula, .styles = null, .expect_idx = 1 },
    }) |shape| {
        const stale = shape.sheet.ptr == sheet_stale.ptr;
        const path = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = shape.sheet, .styles = shape.styles });
        defer a.free(path);
        {
            var wb = try Workbook.open(a, io, path);
            defer wb.deinit();
            _ = try (try wb.sheet(0)).ensureParsed();
            const idx = try wb.addStyle(.{ .font_bold = true, .number_format = "0.0" });
            try testing.expectEqual(shape.expect_idx, idx);
            try (try wb.sheet(0)).setCellStyle("A1", idx);
            try (try wb.sheet(0)).setCell("C1", .{ .number = 7 });
            var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
            r.deinit(a);
            try testing.expect(!wb.hasStagedStyleWork());
            try testing.expect(wb.styles_base == null);
            try testing.expectEqual(@as(usize, 0), (try wb.sheet(0)).deltas.count());
            try testing.expectEqualStrings("1", try cellCache(try wb.sheet(0), "A1"));
            try testing.expectEqualStrings(if (stale) "2" else "999", try cellCache(try wb.sheet(0), "B1"));
            // The base is the extended part's: the next style lands after.
            try testing.expectEqual(shape.expect_idx + 1, try wb.addStyle(.{ .font_italic = true }));
            try testing.expectError(error.RecalcRequiresReopen, wb.markRecalcOnLoad());
        }
        {
            var reopened = try Workbook.open(a, io, out);
            defer reopened.deinit();
            const cell = (try (try reopened.sheet(0)).cellByRef("A1")) orelse return error.TestUnexpectedResult;
            try testing.expectEqual(@as(?u32, shape.expect_idx), cell.style_idx);
            try testing.expectEqualStrings("1", try cellCache(try reopened.sheet(0), "A1"));
            try testing.expectEqualStrings(if (stale) "2" else "999", try cellCache(try reopened.sheet(0), "B1"));
            const sv = (try reopened.styles()) orelse return error.TestUnexpectedResult;
            try testing.expectEqual(@as(usize, shape.expect_idx + 1), sv.cell_xfs.len);
            try testing.expect(sv.fonts[sv.cell_xfs[shape.expect_idx].font_id.?].bold);
            try testing.expectEqual(@as(?u32, 164), sv.cell_xfs[shape.expect_idx].num_fmt_id);
            const rels = ((try reopened.store.part("xl/_rels/workbook.xml.rels")) orelse return error.TestUnexpectedResult).bytes;
            try testing.expect(std.mem.indexOf(u8, rels, "/relationships/styles\" Target=\"styles.xml\"") != null);
        }
        {
            var wb = try Workbook.open(a, io, path);
            defer wb.deinit();
            const idx = try wb.addStyle(.{ .font_bold = true, .number_format = "0.0" });
            try (try wb.sheet(0)).setCellStyle("A1", idx);
            try (try wb.sheet(0)).setCell("C1", .{ .number = 7 });
            var r = try wb.recalculate(a, io, fixed_run, .{});
            r.deinit(a);
            // The in-memory transaction leaves the plan staged.
            try testing.expect(wb.hasStagedStyleWork());
            try wb.save(io, ordered);
        }
        const folded = try readAll(a, io, out);
        defer a.free(folded);
        const by_order = try readAll(a, io, ordered);
        defer a.free(by_order);
        try testing.expectEqualSlices(u8, by_order, folded);
    }
}

test "S3d slice 1: a style alone on a sheet a mark-only candidate does not patch — the live view rebuilt over the folded part at the swap, the next plain save keeping the style (r1 A-TXN-101)" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();
    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const again = try std.fs.path.join(a, &.{ dir, "again.xlsx" });
    defer a.free(again);
    const unregistered = "<worksheet xmlns=\"" ++ ns_main ++ "\"><sheetData><row r=\"1\">" ++
        "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>NOSUCHFN(A1)</f><v>999</v></c>" ++
        "</row></sheetData></worksheet>";
    const src = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = unregistered });
    defer a.free(src);
    var wb = try Workbook.open(a, io, src);
    defer wb.deinit();
    // Parsed before the transaction: the view the swap must replace.
    _ = try (try wb.sheet(0)).ensureParsed();
    const idx = try wb.addStyle(.{ .font_bold = true });
    try (try wb.sheet(0)).setCellStyle("A1", idx);
    var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{ .on_unsupported = .keep_stale_and_mark });
    r.deinit(a);
    try testing.expectEqual(@as(?u32, idx), (try (try wb.sheet(0)).cellByRef("A1")).?.style_idx);
    try (try wb.sheet(0)).setCell("C1", .{ .number = 7 });
    try wb.save(io, again);
    var re = try Workbook.open(a, io, again);
    defer re.deinit();
    try testing.expectEqual(@as(?u32, idx), (try (try re.sheet(0)).cellByRef("A1")).?.style_idx);
    try testing.expectEqualStrings("7", (try (try re.sheet(0)).cellByRef("C1")).?.raw_value.?);
}

test "S3d slice 2: saveWithRecalc carries the per-sheet registrations on both arms — the merge, the comment part and its VML, the hyperlink's relationship in the file; byte-identical to recalculate then save; drained at the swap; the live view rebuilt over the folded part" {
    const a = testing.allocator;
    var threaded: std.Io.Threaded = .init(a, .{});
    defer threaded.deinit();
    const io = threaded.io();

    var tmp = testing.tmpDir(.{});
    defer tmp.cleanup();
    const dir = try tmpPath(a, io, &tmp);
    defer a.free(dir);
    const out = try std.fs.path.join(a, &.{ dir, "out.xlsx" });
    defer a.free(out);
    const ordered = try std.fs.path.join(a, &.{ dir, "ordered.xlsx" });
    defer a.free(ordered);

    for ([_][]const u8{ sheet_stale, sheet_no_formula }) |sheet| {
        const stale = sheet.ptr == sheet_stale.ptr;
        const path = try writeFixture(a, io, dir, "in.xlsx", .{ .sheet = sheet });
        defer a.free(path);
        {
            var wb = try Workbook.open(a, io, path);
            defer wb.deinit();
            const ws = try wb.sheet(0);
            _ = try ws.ensureParsed();
            try ws.addMergedCell("C1:D1");
            try ws.addComment("A1", "me", "note");
            try ws.addHyperlink("B1", "https://example.com/");
            try ws.setRowHeight(0, 24);
            try ws.setCell("C1", .{ .number = 7 });
            var r = try wb.saveWithRecalc(a, io, out, fixed_run, .{});
            r.deinit(a);
            try testing.expect(!wb.hasStagedSheetWork());
            try testing.expectEqual(@as(usize, 0), ws.deltas.count());
            // The live view follows the folded part.
            try testing.expectEqual(@as(usize, 1), (try ws.ensureParsed()).merges.len);
            try testing.expectEqual(@as(usize, 1), (try ws.hyperlinks()).len);
            try testing.expectEqualStrings(if (stale) "2" else "999", try cellCache(ws, "B1"));
            try testing.expectError(error.RecalcRequiresReopen, wb.markRecalcOnLoad());
        }
        {
            var reopened = try Workbook.open(a, io, out);
            defer reopened.deinit();
            const sheet_bytes = ((try reopened.store.part("xl/worksheets/sheet1.xml")) orelse return error.TestUnexpectedResult).bytes;
            try testing.expect(std.mem.indexOf(u8, sheet_bytes, "<row r=\"1\" ht=\"24\" customHeight=\"1\">") != null);
            try testing.expect(std.mem.indexOf(u8, sheet_bytes, "<mergeCells count=\"1\"><mergeCell ref=\"C1:D1\"/></mergeCells>") != null);
            try testing.expect(std.mem.indexOf(u8, sheet_bytes, "<hyperlinks><hyperlink ref=\"B1\" r:id=\"rId1\"") != null);
            try testing.expect(std.mem.indexOf(u8, sheet_bytes, "<legacyDrawing r:id=\"rId3\"") != null);
            try testing.expect(reopened.store.hasPart("xl/comments1.xml"));
            try testing.expect(reopened.store.hasPart("xl/drawings/vmlDrawing1.vml"));
            try testing.expect(reopened.store.hasPart("xl/worksheets/_rels/sheet1.xml.rels"));
            try testing.expectEqualStrings("7", try cellCache(try reopened.sheet(0), "C1"));
        }
        {
            var wb = try Workbook.open(a, io, path);
            defer wb.deinit();
            const ws = try wb.sheet(0);
            try ws.addMergedCell("C1:D1");
            try ws.addComment("A1", "me", "note");
            try ws.addHyperlink("B1", "https://example.com/");
            try ws.setRowHeight(0, 24);
            try ws.setCell("C1", .{ .number = 7 });
            var r = try wb.recalculate(a, io, fixed_run, .{});
            r.deinit(a);
            // The in-memory transaction leaves the registrations staged.
            try testing.expect(wb.hasStagedSheetWork());
            try wb.save(io, ordered);
        }
        const folded = try readAll(a, io, out);
        defer a.free(folded);
        const by_order = try readAll(a, io, ordered);
        defer a.free(by_order);
        try testing.expectEqualSlices(u8, by_order, folded);
    }
}
