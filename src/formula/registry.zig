//! The function registry — metadata framework, the frozen v1 inventory,
//! and the minimal function set M3a2 needs to exercise both
//! (`goal_formula.md` §7, §5.3a, §5.3c).
//!
//! Two things live here and they are deliberately different kinds of
//! thing.
//!
//! **The inventory** (`function_inventory_v1.tsv`) is *committed data*:
//! 183 frozen v1 function names, each tagged with the ladder row that
//! ships it. It is the authoritative count source — every F-batch PR
//! regenerates its number from this file rather than from prose, so the
//! ladder's counts and the implementation cannot drift apart without a
//! test noticing. Adding a row is a ladder change.
//!
//! **The table** (`functions`) is *code*: the functions that actually
//! evaluate today. Each entry declares five things with no defaults —
//! name, arity (with per-slot laziness), coercion classes, volatility,
//! propagation class — because a default is how a wrong answer gets
//! shipped quietly. `test "registry: the five required fields have no
//! defaults"` reads `@typeInfo` and fails if anyone adds one.
//!
//! Why laziness is metadata and not code
//! -------------------------------------
//! §5.3a fixes per form which arms evaluate. Recording that in the table
//! rather than inside each implementation means the evaluator can assert
//! the invariant that ties them together: a `.plain` form must have every
//! slot eager, and a lazy slot must belong to a form the evaluator knows
//! how to defer. Both directions are checked at comptime, so "I made IF
//! lazy" and "the table still says eager" cannot coexist.
//!
//! Why propagation is per function and never per family
//! ---------------------------------------------------
//! §5.3c is explicit and the examples are neighbours: `COUNT` ignores
//! errors found in ranges, `COUNTA` counts them, and `COUNTBLANK`
//! answers a third question entirely. A family-wide rule would get two
//! of those three wrong, so the class is a required field on every entry.
//!
//! Scope note. M3a2 built the framework and registered whichever
//! functions it needed to exercise it. **M4c closes F1a-1** — the
//! twenty names the inventory tags `M4c`, each with a fixture, each
//! pinned to the oracle where a committed manifest decides it and
//! labelled `spec_pinned` where none does. **M4d closes F1a-2**, the
//! seventeen numeric names, and two of them — `SQRT` and `RAND` —
//! were already here as M3a2's framework subjects. That row *pins*
//! them rather than adding them: they are held to the same five-field
//! check, the same fixture-per-name coverage, and the same
//! evidence labelling as the fifteen the row writes. **M4e closes
//! F1b** — the twenty-two aggregate, criteria, lookup and
//! position names — and with it the Core gate of 59, which is M4c's
//! twenty plus M4d's seventeen plus this row's twenty-two, regenerated
//! from the inventory rather than written down. Seven of the
//! twenty-two (`SUM`, `COUNT`, `COUNTA`, `COUNTBLANK`, `COUNTIF`,
//! `SUMIF`, `CHOOSE`) were the framework's borrowed subjects; M4e pins
//! them where they stand, exactly as M4d pinned `SQRT` and `RAND`.
//! Nothing in the table is now unpinned.

const std = @import("std");
const assert = std.debug.assert;

const value = @import("value.zig");
const env = @import("env.zig");
const eval = @import("eval.zig");
const criteria = @import("criteria.zig");
const text = @import("text.zig");
const run_inputs = @import("run_inputs.zig");
const solve = @import("solve.zig");
const serial_date = @import("serial_date.zig");
const numfmt = @import("numfmt.zig");
const casing = @import("zlsx_casing");
const coords = @import("zlsx_refs");

const Value = eval.Value;

/// What an implementation may fail with: everything the evaluator can,
/// plus the two matrix failures the call boundary converts (`EmptyMatrix`
/// → `#CALC!`, `TooManyCells` → a §9 limit).
pub const FnError = eval.EvalError || value.MatrixError;

/// What a plain implementation is handed. A thin handle on the
/// evaluator rather than a copy of its fields: every environment read
/// must go through the accessors so runtime dependency capture cannot be
/// bypassed by an implementation that reaches for `EvalEnv` directly.
pub const CallCtx = struct {
    ev: *eval.Evaluator,

    pub fn arena(self: CallCtx) std.mem.Allocator {
        return self.ev.arena;
    }

    pub fn fidelity(self: CallCtx) value.Fidelity {
        return self.ev.opts.fidelity;
    }

    pub fn rules(self: CallCtx) value.FpRules {
        return value.FpRules.of(self.ev.opts.fidelity);
    }

    /// The single volatile-draw seam. Counted, so "no draw in the dead
    /// branch" is a property of the evaluator rather than of a fixture.
    ///
    /// Fallible since M5a2: with §5.6d's schedule wired, a draw stores
    /// its key, and the alternative to failing — drawing afresh when the
    /// memo cannot be written — would let an out-of-memory condition
    /// silently change a result.
    pub fn draw(self: CallCtx) FnError!f64 {
        return self.ev.opts.draws.draw();
    }

    /// Where the formula lives, for the two functions whose answer *is*
    /// their position. Optional because standalone evaluation has no
    /// stored cell (§5.3b): `ROW()` with no anchor raises
    /// `error.AnchorRequired` rather than guessing 1.
    pub fn site(self: CallCtx) ?eval.EvalSite {
        return self.ev.opts.site;
    }

    /// `collation_v1`, for the five lookup names that take their
    /// equality and their ordering from it (§5.4b). Reached through the
    /// context rather than rebuilt, because a second comparator is the
    /// failure the single-comparator rule exists to prevent.
    pub fn collation(self: CallCtx) value.Collation {
        return self.ev.opts.collation;
    }

    /// §5.4d's compatibility version — what a character is to the five
    /// functions whose answer is a count or a position. Reached through
    /// the context for the same reason the collation is: an
    /// implementation that decided its own would be a second answer to
    /// "how long is this string".
    pub fn cv(self: CallCtx) text.Cv {
        return self.ev.opts.text_compat;
    }

    /// §5.4b's code page, for `CHAR` and `CODE`.
    pub fn platformProfile(self: CallCtx) run_inputs.PlatformProfile {
        return self.ev.opts.platform_profile;
    }

    /// §5.4a's epoch. Every date function reads it through here for the
    /// same reason the text ones read the compatibility version: what a
    /// serial means is a property of the workbook, not of the function
    /// that happened to be called.
    pub fn dateSystem(self: CallCtx) run_inputs.DateSystem {
        return self.ev.opts.date_system;
    }

    /// The serial `NOW()` reports — the run's instant, converted under
    /// the run's epoch and offset.
    ///
    /// Computed rather than cached, and deterministic from `RunInputs`,
    /// so two calls in one formula cannot disagree the way two clock
    /// reads would. `NOW` is still `volatile_fn`: it changes between
    /// RECALCULATIONS, which is a different question from whether it is
    /// stable within one.
    pub fn nowSerial(self: CallCtx) FnError!f64 {
        return serial_date.serialFromUnixMs(
            self.ev.opts.date_system,
            self.ev.opts.now_utc_ms,
            self.ev.opts.utc_offset_min,
        ) catch error.MalformedInput;
    }

    /// M9c1's shared work meter, for the solver names. Reached through
    /// the context for the same reason the collation is: a solver loop
    /// charging a meter of its own would be work the combined budget
    /// never saw, and "evaluator + solvers on ONE budget" is the
    /// contract.
    pub fn work(self: CallCtx) ?*run_inputs.WorkBudget {
        return self.ev.opts.work;
    }
};

pub const Impl = *const fn (ctx: CallCtx, args: []const Value) FnError!Value;

/// Whether a slot's argument is evaluated before the implementation runs.
pub const Laziness = enum {
    eager,
    /// Evaluated only if the form's contract reaches it. Laziness governs
    /// runtime evaluation and volatile draws **only** — the dependency
    /// graph still carries a static edge for the arm (§5.3a).
    lazy,
};

/// What a slot expects, and therefore what the dispatcher coerces it to
/// before the implementation sees it.
pub const CoercionClass = enum {
    /// Coerced through the §5.3b numeric column; text that parses only
    /// under a locale refuses rather than guessing.
    number,
    text,
    /// Excel does not coerce text to a condition: `IF("TRUE",…)` is
    /// `#VALUE!`.
    logical,
    /// Handed over untouched. The implementation inspects the `Value`
    /// itself — `ISBLANK` needs the reference, not its contents.
    value_any,
    /// A range, array, or scalar folded by the implementation, which
    /// applies the `via range` column of the coercion matrix itself.
    /// Never lifted elementwise.
    aggregate,
    /// Must be a reference; anything else is `#VALUE!`.
    reference,
    /// A criterion. Collapsed to a scalar like the numeric classes, but
    /// **not** coerced: `criteria.parse` classifies it, and coercing
    /// `">5"` to a number first would destroy the operator.
    criteria,
    /// A slot the form defers. The dispatcher never evaluates it.
    lazy_any,

    /// Whether a slot of this class participates in elementwise lifting
    /// over an array argument (§5.3b `array where scalar expected`).
    pub fn isScalarClass(self: CoercionClass) bool {
        return switch (self) {
            .number, .text, .logical, .criteria => true,
            .value_any, .aggregate, .reference, .lazy_any => false,
        };
    }
};

/// Arity plus per-slot laziness. `fixed` covers the leading slots;
/// `rest` cycles over everything beyond them, which is what lets `IFS`
/// declare its alternating condition/value tail as a two-slot cycle.
pub const Arity = struct {
    min: u8,
    /// `null` = bounded only by §9's `max_args`.
    max: ?u8,
    fixed: []const Laziness,
    rest: []const Laziness,

    pub fn at(self: Arity, i: usize) Laziness {
        if (i < self.fixed.len) return self.fixed[i];
        assert(self.rest.len > 0);
        return self.rest[(i - self.fixed.len) % self.rest.len];
    }
};

/// The coercion class of each slot, shaped exactly like `Arity`. The two
/// are separate fields because §7 lists them as separate metadata; a
/// comptime check below proves they can never disagree about how many
/// slots there are.
pub const Coercion = struct {
    fixed: []const CoercionClass,
    rest: []const CoercionClass,

    pub fn at(self: Coercion, i: usize) CoercionClass {
        if (i < self.fixed.len) return self.fixed[i];
        assert(self.rest.len > 0);
        return self.rest[(i - self.fixed.len) % self.rest.len];
    }
};

/// `ca` is excluded on purpose (§7): it is a cell-scheduling attribute,
/// not a property of the function.
pub const Volatility = enum {
    stable,
    /// Redrawn every recalculation; the callsite-keyed schedule is M5a2's.
    volatile_fn,
};

/// Which evaluation contract the form follows. Everything except
/// `.plain` is implemented by the evaluator, because deferring an arm
/// means holding an AST index rather than a value.
pub const Form = enum {
    plain,
    let_form,
    if_form,
    choose_form,
    iferror_form,
    ifna_form,
};

pub const Function = struct {
    // ── the five required fields (§7). No defaults, by design. ──
    name: []const u8,
    arity: Arity,
    coercion: Coercion,
    volatility: Volatility,
    propagation: value.PropagationClass,

    // ── the rest of §7's row, where a default is the honest answer ──
    form: Form = .plain,
    /// Present exactly when `form == .plain` (asserted at comptime).
    impl: ?Impl = null,
    /// Returns a reference rather than a value (`INDIRECT`, `OFFSET`).
    reference_producing: bool = false,
    /// Consumes arrays itself instead of being lifted over them (M7a).
    da_aware: bool = false,
    /// Depends on `collation_v1`, and therefore on §5.4b's fold.
    collation_sensitive: bool = false,
    /// Depends on the platform profile (code pages, `CHAR`/`CODE`).
    platform_sensitive: bool = false,
    /// Depends on a §5.4d compatibility version.
    cv_sensitive: bool = false,
    /// Depends on §5.4a's date system. Separate from `cv_sensitive`
    /// because they are different workbook properties with different
    /// owners: one comes from `workbookPr@date1904` and changes what a
    /// serial MEANS, the other comes from the metadata part and changes
    /// what a character IS. `TIME`, `HOUR`, `MINUTE` and `SECOND` are
    /// deliberately NOT flagged — a fraction of a day is the same
    /// fraction under either epoch.
    epoch_sensitive: bool = false,
    /// §5.4b's match policy. `.folded` is the default because the
    /// comparator is: `=`, `SEARCH` and every wildcard consumer fold
    /// before they compare. `.raw` is the exception a function has to
    /// declare — `FIND`, `SUBSTITUTE`, `EXACT` and `CODE` are
    /// case-SENSITIVE, and the pair `FIND`/`SEARCH` exists precisely so
    /// a user can choose. Explicit registry data rather than a comment,
    /// because it is what a later collation change reads to know what it
    /// does not affect.
    match_policy: value.MatchPolicy = .folded,

    /// Whether an array in a scalar slot may be iterated elementwise.
    /// Mixed signatures (a range slot beside a scalar one) are M7a's
    /// decision table, not this row's.
    pub fn liftable(self: Function) bool {
        for (self.coercion.fixed) |c| if (!c.isScalarClass()) return false;
        for (self.coercion.rest) |c| if (!c.isScalarClass()) return false;
        return self.coercion.fixed.len + self.coercion.rest.len > 0;
    }
};

// ─── the table ───────────────────────────────────────────────────

const eager1 = [_]Laziness{.eager};
const eager2 = [_]Laziness{ .eager, .eager };
const lazy1 = [_]Laziness{.lazy};
const none_l = [_]Laziness{};
const none_c = [_]CoercionClass{};

// F1a-2's two signatures. Named rather than spelled inline at fifteen
// call sites, so "this slot takes a number" is one thing to read and one
// thing to get wrong.
const num1 = [_]CoercionClass{.number};
const num2 = [_]CoercionClass{ .number, .number };

// F1c-text's signatures. Same reason as F1a-2's above: named once, so
// "this slot is the text and that one is the count" is one thing to
// read.
const eager3 = [_]Laziness{ .eager, .eager, .eager };
const num3 = [_]CoercionClass{ .number, .number, .number };
const text1 = [_]CoercionClass{.text};
const text2 = [_]CoercionClass{ .text, .text };
const text_num = [_]CoercionClass{ .text, .number };
const text_num_num = [_]CoercionClass{ .text, .number, .number };
const text_text_num = [_]CoercionClass{ .text, .text, .number };

// M8a's signature: the value slot arrives untouched (a number must stay
// a number for the format to see it; text passes through), the format
// slot coerces to text so `TEXT(5,0)` formats under the code "0".
const value_text = [_]CoercionClass{ .value_any, .text };

// M8c / F3 signatures. Same naming discipline as F1a-2's and
// F1c-text's: each shape is spelled once, so "which slot is the
// instance and which is the mode" is one thing to read.
const eager6 = [_]Laziness{ .eager, .eager, .eager, .eager, .eager, .eager };
const text3 = [_]CoercionClass{ .text, .text, .text };
const num_num_log = [_]CoercionClass{ .number, .number, .logical };
const num_num_text = [_]CoercionClass{ .number, .number, .text };
// NETWORKDAYS/WORKDAY: the holiday slot is an aggregate the
// implementation folds itself; the `.INTL` weekend slot is `.value_any`
// because Excel accepts BOTH a number and a "0000011" mask string there,
// and a coercion class would have to pick one.
const num_num_agg = [_]CoercionClass{ .number, .number, .aggregate };
const num_num_any_agg = [_]CoercionClass{ .number, .number, .value_any, .aggregate };
// TEXTBEFORE/TEXTAFTER: text, delimiter, instance_num, match_mode,
// match_end, if_not_found. The last slot is `.value_any` — the caller's
// fallback is returned as itself, whatever it is.
const textbefore_sig = [_]CoercionClass{ .text, .text, .number, .number, .number, .value_any };
// TEXTSPLIT: text, col_delimiter, row_delimiter, ignore_empty,
// match_mode, pad_with.
const textsplit_sig = [_]CoercionClass{ .text, .text, .text, .logical, .number, .value_any };

// F2-DA's signatures (M7a). The array-consuming five hand their grids
// over whole — `.aggregate` and `.value_any` slots are never lifted —
// while SEQUENCE and RANDARRAY are ordinary liftable producers whose
// slots are all scalar classes.
const eager4 = [_]Laziness{ .eager, .eager, .eager, .eager };
const eager5 = [_]Laziness{ .eager, .eager, .eager, .eager, .eager };
const num4 = [_]CoercionClass{ .number, .number, .number, .number };
// M9c1 / F4a-TVM signatures: every slot of all seven is a number.
const num5 = [_]CoercionClass{ .number, .number, .number, .number, .number };
const num6 = [_]CoercionClass{ .number, .number, .number, .number, .number, .number };
const agg1 = [_]CoercionClass{.aggregate};
const filter_c = [_]CoercionClass{ .aggregate, .aggregate, .value_any };
const sort_c = [_]CoercionClass{ .aggregate, .value_any, .value_any, .logical };
const sortby_fixed_c = [_]CoercionClass{ .aggregate, .aggregate };
const sortby_rest_c = [_]CoercionClass{ .number, .aggregate };
const unique_c = [_]CoercionClass{ .aggregate, .logical, .logical };
const randarray_c = [_]CoercionClass{ .number, .number, .number, .number, .logical };

pub const functions = [_]Function{
    // ── zero-argument literals and the volatile probe ──
    .{
        .name = "TRUE",
        .arity = .{ .min = 0, .max = 0, .fixed = &none_l, .rest = &none_l },
        .coercion = .{ .fixed = &none_c, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnTrue,
    },
    .{
        .name = "FALSE",
        .arity = .{ .min = 0, .max = 0, .fixed = &none_l, .rest = &none_l },
        .coercion = .{ .fixed = &none_c, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnFalse,
    },
    .{
        .name = "NA",
        .arity = .{ .min = 0, .max = 0, .fixed = &none_l, .rest = &none_l },
        .coercion = .{ .fixed = &none_c, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnNa,
    },
    .{
        .name = "RAND",
        .arity = .{ .min = 0, .max = 0, .fixed = &none_l, .rest = &none_l },
        .coercion = .{ .fixed = &none_c, .rest = &none_c },
        .volatility = .volatile_fn,
        .propagation = .propagate,
        .impl = fnRand,
    },

    // ── scalar numerics: the liftable shape ──
    //
    // `SQRT` is an F1a-2 row that M3a2 wrote early, as `RAND` above is.
    // M4d pins both; neither moved, because moving a row to prove it
    // belongs to a batch would be proving it about the file rather than
    // about the table. The M4d tests read the inventory instead.
    .{
        .name = "SQRT",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.number}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSqrt,
    },
    .{
        .name = "NOT",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.logical}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnNot,
    },

    // ── M4d / F1a-2: the numeric batch ──
    //
    // Fifteen rows, plus `SQRT` and `RAND` above. Every one of them is
    // `.number`-classed and `.propagate`: the dispatcher coerces, the
    // propagation pass returns on the first error, and the
    // implementation therefore starts from a finite f64 it did not have
    // to re-derive. The two facts that are *not* uniform are the two the
    // tests state name by name — which rows are volatile, and which take
    // more than one argument.
    .{
        .name = "ABS",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnAbs,
    },
    .{
        .name = "SIGN",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSign,
    },
    .{
        .name = "INT",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnInt,
    },
    // ROUND/ROUNDUP/ROUNDDOWN take the digit count as a required second
    // argument; TRUNC's is optional and defaults to 0, which is the only
    // difference between `TRUNC(x)` and `ROUNDDOWN(x,0)`.
    .{
        .name = "ROUND",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnRound,
    },
    .{
        .name = "ROUNDUP",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnRoundUp,
    },
    .{
        .name = "ROUNDDOWN",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnRoundDown,
    },
    .{
        .name = "TRUNC",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnTrunc,
    },
    .{
        .name = "MOD",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnMod,
    },
    .{
        .name = "POWER",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnPower,
    },
    .{
        .name = "SIN",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSin,
    },
    .{
        .name = "EXP",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnExp,
    },
    .{
        .name = "LN",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnLn,
    },
    .{
        .name = "LOG",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnLog,
    },
    .{
        .name = "LOG10",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnLog10,
    },
    .{
        .name = "PI",
        .arity = .{ .min = 0, .max = 0, .fixed = &none_l, .rest = &none_l },
        .coercion = .{ .fixed = &none_c, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnPi,
    },
    // The batch's second volatile, and the only one M4d adds. It draws
    // exactly once per call from the same counted seam `RAND` uses —
    // see `fnRandBetween` for why a rejection sampler would have been
    // the wrong instrument here.
    .{
        .name = "RANDBETWEEN",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .volatile_fn,
        .propagation = .propagate,
        .impl = fnRandBetween,
    },

    // ── the `observe` class: looking at an error without becoming one ──
    .{
        .name = "ISERROR",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .observe,
        .impl = fnIsError,
    },
    .{
        .name = "ISNUMBER",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .observe,
        .impl = fnIsNumber,
    },
    .{
        .name = "ISBLANK",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .observe,
        .impl = fnIsBlank,
    },
    .{
        .name = "ISERR",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .observe,
        .impl = fnIsErr,
    },
    .{
        .name = "ISNA",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .observe,
        .impl = fnIsNa,
    },
    .{
        .name = "ISLOGICAL",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .observe,
        .impl = fnIsLogical,
    },
    .{
        .name = "ISTEXT",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .observe,
        .impl = fnIsText,
    },

    // ── N and T: they inspect the value like the IS-family and then
    //    *become* something else, so they read `.value_any` and
    //    `.propagate`. Not `.number`/`.text`: those classes coerce, and
    //    Excel's `N("7")` is 0 where the numeric class would answer 7. ──
    .{
        .name = "N",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnN,
    },
    .{
        .name = "T",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.value_any}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnT,
    },

    // ── eager logical folds. Excel does NOT short-circuit these. ──
    .{
        .name = "AND",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnAnd,
    },
    .{
        .name = "OR",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnOr,
    },
    .{
        .name = "IFS",
        .arity = .{ .min = 2, .max = null, .fixed = &none_l, .rest = &eager2 },
        .coercion = .{
            .fixed = &none_c,
            .rest = &[_]CoercionClass{ .value_any, .value_any },
        },
        .volatility = .stable,
        .propagation = .observe,
        .impl = fnIfs,
    },
    .{
        .name = "SWITCH",
        .arity = .{ .min = 3, .max = null, .fixed = &eager1, .rest = &eager1 },
        .coercion = .{
            .fixed = &[_]CoercionClass{.value_any},
            .rest = &[_]CoercionClass{.value_any},
        },
        .volatility = .stable,
        .propagation = .observe,
        .collation_sensitive = true,
        .impl = fnSwitch,
    },

    // ── aggregates: the three-way COUNT split §5.3c names by hand ──
    .{
        .name = "PRODUCT",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnProduct,
    },
    .{
        .name = "TAKE",
        .arity = .{ .min = 2, .max = 3, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .impl = fnTake,
    },
    .{
        .name = "DROP",
        .arity = .{ .min = 2, .max = 3, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .impl = fnDrop,
    },
    .{
        .name = "CHOOSECOLS",
        .arity = .{ .min = 2, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .impl = fnChoosecols,
    },
    .{
        .name = "HSTACK",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .impl = fnHstack,
    },
    .{
        .name = "VSTACK",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .impl = fnVstack,
    },
    .{
        .name = "SUM",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSum,
    },
    .{
        .name = "COUNT",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnCount,
    },
    .{
        .name = "COUNTA",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnCountA,
    },
    .{
        .name = "COUNTBLANK",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.reference}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnCountBlank,
    },
    .{
        .name = "AVERAGE",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnAverage,
    },
    // MIN and MAX are **not** `collation_sensitive`, and that is a
    // decision rather than an omission: §5.4b names them as the
    // comparator's one exception, because they never compare text at
    // all — a direct text argument coerces or is `#VALUE!`, text found
    // in a range is ignored, and no numbers anywhere is 0.
    .{
        .name = "MIN",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnMin,
    },
    .{
        .name = "MAX",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnMax,
    },
    .{
        .name = "SUMPRODUCT",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSumProduct,
    },

    // ── criteria: the two shapes §5.6a's alignment rule distinguishes ──
    .{
        .name = "COUNTIF",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .reference, .criteria },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnCountIf,
    },
    .{
        .name = "SUMIF",
        .arity = .{ .min = 2, .max = 3, .fixed = &[_]Laziness{ .eager, .eager, .eager }, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .reference, .criteria, .reference },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnSumIf,
    },
    .{
        .name = "AVERAGEIF",
        .arity = .{ .min = 2, .max = 3, .fixed = &[_]Laziness{ .eager, .eager, .eager }, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .reference, .criteria, .reference },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnAverageIf,
    },

    // ── M7b2: the `*IFS` family. One aligned N-way scan each
    //    (`criteria.scan` under `.require_equal` — §5.6a), never N
    //    scans; the alternating range/criterion tail is the same
    //    two-slot cycle `IFS` declares. The aggregation range leads
    //    where there is one, which is why `COUNTIFS` alone starts its
    //    cycle at slot zero. ──
    .{
        .name = "SUMIFS",
        .arity = .{ .min = 3, .max = null, .fixed = &eager1, .rest = &eager2 },
        .coercion = .{
            .fixed = &[_]CoercionClass{.reference},
            .rest = &[_]CoercionClass{ .reference, .criteria },
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnSumIfs,
    },
    .{
        .name = "COUNTIFS",
        .arity = .{ .min = 2, .max = null, .fixed = &none_l, .rest = &eager2 },
        .coercion = .{
            .fixed = &none_c,
            .rest = &[_]CoercionClass{ .reference, .criteria },
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnCountIfs,
    },
    .{
        .name = "AVERAGEIFS",
        .arity = .{ .min = 3, .max = null, .fixed = &eager1, .rest = &eager2 },
        .coercion = .{
            .fixed = &[_]CoercionClass{.reference},
            .rest = &[_]CoercionClass{ .reference, .criteria },
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnAverageIfs,
    },
    .{
        .name = "MINIFS",
        .arity = .{ .min = 3, .max = null, .fixed = &eager1, .rest = &eager2 },
        .coercion = .{
            .fixed = &[_]CoercionClass{.reference},
            .rest = &[_]CoercionClass{ .reference, .criteria },
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnMinIfs,
    },
    .{
        .name = "MAXIFS",
        .arity = .{ .min = 3, .max = null, .fixed = &eager1, .rest = &eager2 },
        .coercion = .{
            .fixed = &[_]CoercionClass{.reference},
            .rest = &[_]CoercionClass{ .reference, .criteria },
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnMaxIfs,
    },

    // ── M7b3: the F2-stats family. Eleven names, ONE numeric
    //    collection with SUM's range/direct split, and the order
    //    statistics share one ascending sort of it (§7). None compares
    //    text — MIN/MAX's exception to `collation_v1` (§5.4b) extends
    //    to the whole family — and an error inside a range is the
    //    fold's error, found in §5.6a order by the collector, where
    //    the criteria family above treats it as a matchable value.
    //    The six variadic names are `.propagate`; the five fixed-slot
    //    names are `per_function_provenance` for the lookups' reason:
    //    their collection arrives as a reference the dispatcher cannot
    //    see an error inside, so §5.3c's declaration order is taken by
    //    the implementations, collection slot included. ──
    .{
        .name = "MEDIAN",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnMedian,
    },
    .{
        .name = "MODE.SNGL",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnModeSngl,
    },
    .{
        .name = "STDEV.P",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnStdevP,
    },
    .{
        .name = "STDEV.S",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnStdevS,
    },
    .{
        .name = "VAR.P",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnVarP,
    },
    .{
        .name = "VAR.S",
        .arity = .{ .min = 1, .max = null, .fixed = &none_l, .rest = &eager1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.aggregate} },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnVarS,
    },
    .{
        .name = "PERCENTILE.INC",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .aggregate, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnPercentileInc,
    },
    .{
        .name = "QUARTILE.INC",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .aggregate, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnQuartileInc,
    },
    .{
        .name = "RANK.EQ",
        .arity = .{ .min = 2, .max = 3, .fixed = &[_]Laziness{ .eager, .eager, .eager }, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .number, .aggregate, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnRankEq,
    },
    .{
        .name = "LARGE",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .aggregate, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnLarge,
    },
    .{
        .name = "SMALL",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .aggregate, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnSmall,
    },

    // ── lookups: the five names that take BOTH their equality and
    //    their ordering from `collation_v1` (§5.4b), which is exactly
    //    what MIN and MAX above do not.
    //
    //    All five are `per_function_provenance` rather than
    //    `propagate`, for a reason §5.3c states and this is the first
    //    batch to meet: an error found INSIDE a lookup table is not the
    //    lookup's error — it is a value the lookup may or may not
    //    return. The dispatcher's first-error scan cannot draw that
    //    line (it sees evaluated scalars, and a table arrives as a
    //    reference), and it cannot see an error in the KEY slot either,
    //    which is `.value_any` and therefore also often a reference. So
    //    §5.3c's declaration order is taken by `lookupPropagate` below,
    //    where both halves are one rule. ──
    .{
        .name = "VLOOKUP",
        .arity = .{
            .min = 3,
            .max = 4,
            .fixed = &[_]Laziness{ .eager, .eager, .eager, .eager },
            .rest = &none_l,
        },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .value_any, .aggregate, .number, .logical },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnVLookup,
    },
    .{
        .name = "HLOOKUP",
        .arity = .{
            .min = 3,
            .max = 4,
            .fixed = &[_]Laziness{ .eager, .eager, .eager, .eager },
            .rest = &none_l,
        },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .value_any, .aggregate, .number, .logical },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnHLookup,
    },
    .{
        .name = "MATCH",
        .arity = .{ .min = 2, .max = 3, .fixed = &[_]Laziness{ .eager, .eager, .eager }, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .value_any, .aggregate, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnMatch,
    },
    .{
        .name = "XLOOKUP",
        .arity = .{
            .min = 3,
            .max = 6,
            .fixed = &[_]Laziness{ .eager, .eager, .eager, .eager, .eager, .eager },
            .rest = &none_l,
        },
        .coercion = .{
            .fixed = &[_]CoercionClass{
                .value_any, .aggregate, .aggregate,
                .value_any, .number,    .number,
            },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnXLookup,
    },
    .{
        .name = "XMATCH",
        .arity = .{
            .min = 2,
            .max = 4,
            .fixed = &[_]Laziness{ .eager, .eager, .eager, .eager },
            .rest = &none_l,
        },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .value_any, .aggregate, .number, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .collation_sensitive = true,
        .impl = fnXMatch,
    },
    .{
        .name = "INDEX",
        .arity = .{ .min = 2, .max = 3, .fixed = &[_]Laziness{ .eager, .eager, .eager }, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .aggregate, .number, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnIndex,
    },

    // ── position: what a reference IS, rather than what it holds. The
    //    zero-argument forms are the only site-dependent rows in the
    //    registry, which is why `CallCtx.site` exists. ──
    .{
        .name = "ROW",
        .arity = .{ .min = 0, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.reference}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnRow,
    },
    .{
        .name = "COLUMN",
        .arity = .{ .min = 0, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.reference}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnColumn,
    },
    .{
        .name = "ROWS",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.aggregate}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnRows,
    },
    .{
        .name = "COLUMNS",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{.aggregate}, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnColumns,
    },
    // ADDRESS belongs with the position family: it answers what a
    // reference is SPELLED like, from numbers. It is deliberately NOT
    // `reference_producing` — its result is text, and only `INDIRECT`
    // turns text back into a reference (the M5a2 gate counts on the
    // pair staying exactly two).
    .{
        .name = "ADDRESS",
        .arity = .{ .min = 2, .max = 5, .fixed = &eager5, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .number, .number, .number, .logical, .text },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnAddress,
    },

    // ── M5a2: the two reference-PRODUCING rows (§7). They belong
    //    beside the position family because they answer the same kind
    //    of question — what a reference is rather than what it holds —
    //    and they are the only two rows in v1 that carry a reference
    //    OUT of a call. Both are volatile: Excel recalculates them
    //    every pass because the reference they name can move without
    //    anything they depend on changing, which is precisely why
    //    §5.6e needs an outer loop at all. ──
    .{
        .name = "INDIRECT",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .text, .logical },
            .rest = &none_c,
        },
        .volatility = .volatile_fn,
        .propagation = .propagate,
        .impl = fnIndirect,
        .reference_producing = true,
    },
    .{
        .name = "OFFSET",
        .arity = .{
            .min = 3,
            .max = 5,
            .fixed = &[_]Laziness{ .eager, .eager, .eager, .eager, .eager },
            .rest = &none_l,
        },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .reference, .number, .number, .number, .number },
            .rest = &none_c,
        },
        .volatility = .volatile_fn,
        .propagation = .propagate,
        .impl = fnOffset,
        .reference_producing = true,
    },

    // ── M4f / F1c-text: nineteen names, and the first rows whose
    //    answer depends on what a *character* is (§5.4d). The
    //    `cv_sensitive` flag marks the seven that count or index in
    //    units; the rest operate on whole strings and cannot tell the
    //    two versions apart. ──
    .{
        .name = "LEN",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .cv_sensitive = true,
        .impl = fnLen,
    },
    .{
        .name = "LEFT",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &text_num, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .cv_sensitive = true,
        .impl = fnLeft,
    },
    .{
        .name = "RIGHT",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &text_num, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .cv_sensitive = true,
        .impl = fnRight,
    },
    .{
        .name = "MID",
        .arity = .{ .min = 3, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &text_num_num, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .cv_sensitive = true,
        .impl = fnMid,
    },
    .{
        .name = "REPLACE",
        .arity = .{
            .min = 4,
            .max = 4,
            .fixed = &[_]Laziness{ .eager, .eager, .eager, .eager },
            .rest = &none_l,
        },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .text, .number, .number, .text },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .propagate,
        .cv_sensitive = true,
        .impl = fnReplace,
    },
    .{
        .name = "FIND",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &text_text_num, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .cv_sensitive = true,
        // Case-sensitive and wildcard-free. `FIND` and `SEARCH` are the
        // same question asked two ways, and this field is the difference.
        .match_policy = .raw,
        .impl = fnFind,
    },
    .{
        .name = "SEARCH",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &text_text_num, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .cv_sensitive = true,
        .collation_sensitive = true,
        .match_policy = .folded,
        .impl = fnSearch,
    },

    // ── whole-string operations: no index, so no compatibility
    //    version can reach them. ──
    .{
        .name = "UPPER",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnUpper,
    },
    .{
        .name = "LOWER",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnLower,
    },
    .{
        .name = "TRIM",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnTrim,
    },
    .{
        .name = "EXACT",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &text2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        // The whole point of `EXACT`: it is the one comparison in the
        // language that does NOT fold.
        .match_policy = .raw,
        .impl = fnExact,
    },
    .{
        .name = "SUBSTITUTE",
        .arity = .{
            .min = 3,
            .max = 4,
            .fixed = &[_]Laziness{ .eager, .eager, .eager, .eager },
            .rest = &none_l,
        },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .text, .text, .text, .number },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .propagate,
        .match_policy = .raw,
        .impl = fnSubstitute,
    },
    .{
        .name = "REPT",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &text_num, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnRept,
    },
    .{
        .name = "VALUE",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnValue,
    },
    .{
        .name = "CHAR",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .platform_sensitive = true,
        .impl = fnChar,
    },
    .{
        .name = "CODE",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .platform_sensitive = true,
        // A code page position is a byte, not a comparison: folding
        // first would make `CODE("a")` and `CODE("A")` the same number.
        .match_policy = .raw,
        .impl = fnCode,
    },

    // ── joining: `CONCAT` and `TEXTJOIN` take ranges, `CONCATENATE`
    //    does not. That is the whole difference between the first and
    //    the third, and it is a coercion class rather than a comment. ──
    .{
        .name = "CONCAT",
        .arity = .{ .min = 1, .max = null, .fixed = &eager1, .rest = &eager1 },
        .coercion = .{
            .fixed = &[_]CoercionClass{.aggregate},
            .rest = &[_]CoercionClass{.aggregate},
        },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnConcat,
    },
    .{
        .name = "CONCATENATE",
        .arity = .{ .min = 1, .max = null, .fixed = &eager1, .rest = &eager1 },
        .coercion = .{ .fixed = &text1, .rest = &text1 },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnConcatenate,
    },
    .{
        .name = "TEXTJOIN",
        .arity = .{
            .min = 3,
            .max = null,
            .fixed = &[_]Laziness{ .eager, .eager, .eager },
            .rest = &eager1,
        },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .text, .logical, .aggregate },
            .rest = &[_]CoercionClass{.aggregate},
        },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnTextJoin,
    },

    // ── M4g / F1c-date: fifteen names over §5.4a's two epochs. The
    //    serial is the value; the epoch is what it means. ──
    .{
        .name = "DATE",
        .arity = .{ .min = 3, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num3, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnDate,
    },
    .{
        .name = "TIME",
        .arity = .{ .min = 3, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num3, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        // A time is a fraction of a day and never touches the calendar,
        // so it is the one constructor both epochs agree about.
        .impl = fnTime,
    },
    .{
        .name = "YEAR",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnYear,
    },
    .{
        .name = "MONTH",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnMonth,
    },
    .{
        .name = "DAY",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnDay,
    },
    .{
        .name = "HOUR",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnHour,
    },
    .{
        .name = "MINUTE",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnMinute,
    },
    .{
        .name = "SECOND",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSecond,
    },
    .{
        .name = "WEEKDAY",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnWeekday,
    },
    .{
        .name = "EDATE",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnEdate,
    },
    .{
        .name = "EOMONTH",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnEomonth,
    },
    .{
        .name = "DATEVALUE",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnDateValue,
    },
    .{
        .name = "TIMEVALUE",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnTimeValue,
    },
    // The two volatiles. `TODAY` is `NOW` floored, and both take their
    // instant from `RunInputs` rather than from a clock — which is what
    // makes a recalc reproducible and a fixture possible.
    .{
        .name = "TODAY",
        .arity = .{ .min = 0, .max = 0, .fixed = &none_l, .rest = &none_l },
        .coercion = .{ .fixed = &none_c, .rest = &none_c },
        .volatility = .volatile_fn,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnToday,
    },
    .{
        .name = "NOW",
        .arity = .{ .min = 0, .max = 0, .fixed = &none_l, .rest = &none_l },
        .coercion = .{ .fixed = &none_c, .rest = &none_c },
        .volatility = .volatile_fn,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnNow,
    },

    // ── M7a / F2-DA: the dynamic-array natives (§5.8a). `da_aware`
    //    is the literal statement that a function consumes its arrays
    //    itself: the five that carry it are never lifted, because none
    //    of their array-bearing slots is a scalar class. SEQUENCE and
    //    RANDARRAY only *produce* rectangles — their slots are scalar,
    //    so they lift like any other function and their per-element
    //    results reduce to top-left (§5.3b's nested-array rule). ──
    .{
        .name = "FILTER",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &filter_c, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .impl = fnFilter,
    },
    .{
        .name = "RANDARRAY",
        .arity = .{ .min = 0, .max = 5, .fixed = &eager5, .rest = &none_l },
        .coercion = .{ .fixed = &randarray_c, .rest = &none_c },
        .volatility = .volatile_fn,
        .propagation = .propagate,
        .impl = fnRandArray,
    },
    .{
        .name = "SEQUENCE",
        .arity = .{ .min = 1, .max = 4, .fixed = &eager4, .rest = &none_l },
        .coercion = .{ .fixed = &num4, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSequence,
    },
    .{
        .name = "SORT",
        .arity = .{ .min = 1, .max = 4, .fixed = &eager4, .rest = &none_l },
        .coercion = .{ .fixed = &sort_c, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .collation_sensitive = true,
        .impl = fnSort,
    },
    .{
        .name = "SORTBY",
        .arity = .{ .min = 2, .max = null, .fixed = &eager2, .rest = &eager2 },
        .coercion = .{ .fixed = &sortby_fixed_c, .rest = &sortby_rest_c },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .collation_sensitive = true,
        .impl = fnSortBy,
    },
    .{
        .name = "TRANSPOSE",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &agg1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .impl = fnTranspose,
    },
    .{
        .name = "UNIQUE",
        .arity = .{ .min = 1, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &unique_c, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .da_aware = true,
        .collation_sensitive = true,
        .impl = fnUnique,
    },

    // ── the lazy forms. No `impl`: deferring an arm means holding an
    //    AST index, which only the evaluator has. ──
    .{
        .name = "LET",
        .arity = .{ .min = 3, .max = null, .fixed = &none_l, .rest = &lazy1 },
        .coercion = .{ .fixed = &none_c, .rest = &[_]CoercionClass{.lazy_any} },
        .volatility = .stable,
        .propagation = .observe,
        .form = .let_form,
    },
    .{
        .name = "IF",
        .arity = .{ .min = 2, .max = 3, .fixed = &[_]Laziness{ .eager, .lazy, .lazy }, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .value_any, .lazy_any, .lazy_any },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .observe,
        .form = .if_form,
    },
    .{
        .name = "CHOOSE",
        .arity = .{ .min = 2, .max = null, .fixed = &eager1, .rest = &lazy1 },
        .coercion = .{
            .fixed = &[_]CoercionClass{.value_any},
            .rest = &[_]CoercionClass{.lazy_any},
        },
        .volatility = .stable,
        .propagation = .observe,
        .form = .choose_form,
    },
    .{
        .name = "IFERROR",
        .arity = .{ .min = 2, .max = 2, .fixed = &[_]Laziness{ .eager, .lazy }, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .value_any, .lazy_any },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .observe,
        .form = .iferror_form,
    },
    .{
        .name = "IFNA",
        .arity = .{ .min = 2, .max = 2, .fixed = &[_]Laziness{ .eager, .lazy }, .rest = &none_l },
        .coercion = .{
            .fixed = &[_]CoercionClass{ .value_any, .lazy_any },
            .rest = &none_c,
        },
        .volatility = .stable,
        .propagation = .observe,
        .form = .ifna_form,
    },

    // ── M8a: TEXT — the one name of its row, over numfmt_v1. The
    //    format grammar, the support matrix and every rendered byte
    //    live in `numfmt.zig`; this row is only the wiring. ──
    .{
        .name = "TEXT",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &value_text, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnText,
    },

    // ── M8b: PROPER — the one name of its row, over casing_v1. Word
    //    segmentation decides WHICH scalars title-case, the M4f tables
    //    decide what title-casing IS, and both halves live in
    //    `unicode/casing.zig` (`toProper`) — this row is only the
    //    wiring. Whole-string like UPPER/LOWER: no index survives it,
    //    so no compatibility version or collation can reach it. ──
    .{
        .name = "PROPER",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnProper,
    },

    // ── M8c / F3: the batch that arrives in volume. Nine text names
    //    and ten date names; the text half rides the layers earlier
    //    rows built (numfmt_v1 renders FIXED/DOLLAR, §5.3b's split
    //    parses NUMBERVALUE, criteria's fold matches the TEXTBEFORE
    //    family), the date half rides `serial_date` and counts
    //    weekdays over SERIALS, which is M4g decision 1 applied to
    //    every function that asks what day a serial is. ──
    .{
        .name = "CLEAN",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnClean,
    },
    // UNICHAR/UNICODE complete M4f's CHAR/CODE pair: same shapes, no
    // platform flag — a Unicode scalar is the same character on every
    // platform, which is the entire difference between the pairs.
    .{
        .name = "UNICHAR",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnUnichar,
    },
    .{
        .name = "UNICODE",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        // Raw like CODE: it reports the code point that is there, and a
        // fold would report a different string's.
        .match_policy = .raw,
        .impl = fnUnicode,
    },
    .{
        .name = "FIXED",
        .arity = .{ .min = 1, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num_num_log, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnFixed,
    },
    .{
        .name = "DOLLAR",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnDollar,
    },
    .{
        .name = "NUMBERVALUE",
        .arity = .{ .min = 1, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &text3, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnNumberValue,
    },
    .{
        .name = "TEXTBEFORE",
        .arity = .{ .min = 2, .max = 6, .fixed = &eager6, .rest = &none_l },
        .coercion = .{ .fixed = &textbefore_sig, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        // `.arg_selected`: the third pair of eyes is the `match_mode`
        // argument, not the registry — §5.4b's policy row says exactly
        // that, and the implementation reads the argument.
        .match_policy = .arg_selected,
        .collation_sensitive = true,
        .impl = fnTextBefore,
    },
    .{
        .name = "TEXTAFTER",
        .arity = .{ .min = 2, .max = 6, .fixed = &eager6, .rest = &none_l },
        .coercion = .{ .fixed = &textbefore_sig, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .match_policy = .arg_selected,
        .collation_sensitive = true,
        .impl = fnTextAfter,
    },
    .{
        .name = "TEXTSPLIT",
        .arity = .{ .min = 2, .max = 6, .fixed = &eager6, .rest = &none_l },
        .coercion = .{ .fixed = &textsplit_sig, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .match_policy = .arg_selected,
        .collation_sensitive = true,
        .impl = fnTextSplit,
    },
    // The date half. `DAYS` alone stays unflagged: a difference of two
    // serials is the same number under either epoch — TIME's honesty,
    // §7's discipline. Everything that reads a calendar field or a
    // week boundary is epoch-flagged.
    .{
        .name = "DAYS",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnDays,
    },
    .{
        .name = "DAYS360",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num_num_log, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnDays360,
    },
    .{
        .name = "DATEDIF",
        .arity = .{ .min = 3, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num_num_text, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnDatedif,
    },
    .{
        .name = "YEARFRAC",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num3, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnYearfrac,
    },
    .{
        .name = "ISOWEEKNUM",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &num1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnIsoWeekNum,
    },
    .{
        .name = "WEEKNUM",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnWeekNum,
    },
    .{
        .name = "NETWORKDAYS",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num_num_agg, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnNetworkdays,
    },
    .{
        .name = "NETWORKDAYS.INTL",
        .arity = .{ .min = 2, .max = 4, .fixed = &eager4, .rest = &none_l },
        .coercion = .{ .fixed = &num_num_any_agg, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnNetworkdaysIntl,
    },
    .{
        .name = "WORKDAY",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num_num_agg, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnWorkday,
    },
    .{
        .name = "WORKDAY.INTL",
        .arity = .{ .min = 2, .max = 4, .fixed = &eager4, .rest = &none_l },
        .coercion = .{ .fixed = &num_num_any_agg, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnWorkdayIntl,
    },

    // ── M9c1 / F4a-TVM: seven names over ONE equation ────────────
    //
    // pv·(1+r)ⁿ + pmt·(1+r·type)·((1+r)ⁿ−1)/r + fv = 0, OpenFormula's
    // statement of Excel's TVM identity. Five of the seven are that
    // equation solved for a variable in closed form; `NPER` closes
    // through logarithms; `RATE` is the batch's one solver consumer
    // and the reason `solve.zig` exists. Every slot is a number and
    // every function is pure arithmetic — no epoch, no code page, no
    // collation, no draw — so the flags below are all defaults and
    // the flags test states that on purpose.
    .{
        .name = "PMT",
        .arity = .{ .min = 3, .max = 5, .fixed = &eager5, .rest = &none_l },
        .coercion = .{ .fixed = &num5, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnPmt,
    },
    .{
        .name = "IPMT",
        .arity = .{ .min = 4, .max = 6, .fixed = &eager6, .rest = &none_l },
        .coercion = .{ .fixed = &num6, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnIpmt,
    },
    .{
        .name = "PPMT",
        .arity = .{ .min = 4, .max = 6, .fixed = &eager6, .rest = &none_l },
        .coercion = .{ .fixed = &num6, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnPpmt,
    },
    .{
        .name = "PV",
        .arity = .{ .min = 3, .max = 5, .fixed = &eager5, .rest = &none_l },
        .coercion = .{ .fixed = &num5, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnPv,
    },
    .{
        .name = "FV",
        .arity = .{ .min = 3, .max = 5, .fixed = &eager5, .rest = &none_l },
        .coercion = .{ .fixed = &num5, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnFv,
    },
    .{
        .name = "RATE",
        .arity = .{ .min = 3, .max = 6, .fixed = &eager6, .rest = &none_l },
        .coercion = .{ .fixed = &num6, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnRate,
    },
    .{
        .name = "NPER",
        .arity = .{ .min = 3, .max = 5, .fixed = &eager5, .rest = &none_l },
        .coercion = .{ .fixed = &num5, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnNper,
    },

    // ── M9c2 / F4a-flows: eight names over schedules ─────────────
    //
    // The TVM batch above prices ONE level payment; this batch prices
    // a SCHEDULE — flows folded out of ranges (NPV, IRR), flows paired
    // with dates (XNPV, XIRR), or a book value walked down a
    // depreciation table (SLN, SYD, DB, DDB). The four schedule
    // readers are the milestone's first aggregate consumers of §5.3c's
    // fold, so they split by shape exactly the way M7b3's statistics
    // did: collection-first names (IRR, XIRR — a guess slot trails the
    // collection) take declaration order themselves; scalar-first
    // names (NPV, XNPV) let the dispatcher propagate. XNPV and XIRR
    // read date serials under the ACTIVE epoch and say so; nothing
    // else in the batch touches a date, a code page, or a draw.
    .{
        .name = "NPV",
        .arity = .{ .min = 2, .max = null, .fixed = &eager1, .rest = &eager1 },
        .coercion = .{ .fixed = &[_]CoercionClass{.number}, .rest = &agg1 },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnNpv,
    },
    .{
        .name = "IRR",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{ .aggregate, .number }, .rest = &none_c },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .impl = fnIrr,
    },
    .{
        .name = "XNPV",
        .arity = .{ .min = 3, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{ .number, .aggregate, .aggregate }, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .epoch_sensitive = true,
        .impl = fnXnpv,
    },
    .{
        .name = "XIRR",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{ .aggregate, .aggregate, .number }, .rest = &none_c },
        .volatility = .stable,
        .propagation = .per_function_provenance,
        .epoch_sensitive = true,
        .impl = fnXirr,
    },
    .{
        .name = "SLN",
        .arity = .{ .min = 3, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &num3, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSln,
    },
    .{
        .name = "SYD",
        .arity = .{ .min = 4, .max = 4, .fixed = &eager4, .rest = &none_l },
        .coercion = .{ .fixed = &num4, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnSyd,
    },
    .{
        .name = "DB",
        .arity = .{ .min = 4, .max = 5, .fixed = &eager5, .rest = &none_l },
        .coercion = .{ .fixed = &num5, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnDb,
    },
    .{
        .name = "DDB",
        .arity = .{ .min = 4, .max = 5, .fixed = &eager5, .rest = &none_l },
        .coercion = .{ .fixed = &num5, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnDdb,
    },

    // ── M9d / F4b engineering: the last twenty names ─────────────
    //
    // The inventory's final batch, and the registry's closing entries:
    // after this block every name the v1 inventory freezes resolves.
    // Four families and a pair: `CONVERT` over one unit table (the doc
    // page's groups, factors and case-sensitive prefixes — `#N/A` for
    // a unit that does not exist, a binary prefix off the information
    // group, or a cross-group pair); the six base-conversion names
    // over one ten-character two's-complement window (40 bits hex, 30
    // octal, 10 binary); the five BIT* names over 48-bit nonnegative
    // integers; the complex six over one parse/format pair whose text
    // IS the value; and DELTA/GESTEP, the batch's two comparisons
    // written as numbers. Nothing here draws, reads a date, or touches
    // a code page — and nothing divides by a value a caller controls:
    // F4b is the ladder's first batch with NO `#DIV/0!` plane at all.
    .{
        .name = "CONVERT",
        .arity = .{ .min = 3, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{ .number, .text, .text }, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnConvert,
    },
    .{
        .name = "DELTA",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnDelta,
    },
    .{
        .name = "GESTEP",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnGestep,
    },
    .{
        .name = "BIN2DEC",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnBin2Dec,
    },
    .{
        .name = "DEC2BIN",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnDec2Bin,
    },
    .{
        .name = "HEX2DEC",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnHex2Dec,
    },
    .{
        .name = "DEC2HEX",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnDec2Hex,
    },
    .{
        .name = "OCT2DEC",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnOct2Dec,
    },
    .{
        .name = "DEC2OCT",
        .arity = .{ .min = 1, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnDec2Oct,
    },
    .{
        .name = "BITAND",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnBitand,
    },
    .{
        .name = "BITOR",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnBitor,
    },
    .{
        .name = "BITXOR",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnBitxor,
    },
    .{
        .name = "BITLSHIFT",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnBitlshift,
    },
    .{
        .name = "BITRSHIFT",
        .arity = .{ .min = 2, .max = 2, .fixed = &eager2, .rest = &none_l },
        .coercion = .{ .fixed = &num2, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnBitrshift,
    },
    .{
        .name = "COMPLEX",
        .arity = .{ .min = 2, .max = 3, .fixed = &eager3, .rest = &none_l },
        .coercion = .{ .fixed = &[_]CoercionClass{ .number, .number, .text }, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnComplex,
    },
    .{
        .name = "IMREAL",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnImreal,
    },
    .{
        .name = "IMAGINARY",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnImaginary,
    },
    .{
        .name = "IMABS",
        .arity = .{ .min = 1, .max = 1, .fixed = &eager1, .rest = &none_l },
        .coercion = .{ .fixed = &text1, .rest = &none_c },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnImabs,
    },
    .{
        .name = "IMSUM",
        .arity = .{ .min = 1, .max = null, .fixed = &eager1, .rest = &eager1 },
        .coercion = .{ .fixed = &text1, .rest = &text1 },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnImsum,
    },
    .{
        .name = "IMPRODUCT",
        .arity = .{ .min = 1, .max = null, .fixed = &eager1, .rest = &eager1 },
        .coercion = .{ .fixed = &text1, .rest = &text1 },
        .volatility = .stable,
        .propagation = .propagate,
        .impl = fnImproduct,
    },
};

/// §5.9 call-position resolution: case-folded over the decoded symbol
/// layer. Function names are ASCII, so the fold is `std.ascii`'s and
/// needs no allocation.
pub fn lookup(name: []const u8) ?*const Function {
    for (&functions) |*f| {
        if (std.ascii.eqlIgnoreCase(f.name, name)) return f;
    }
    return null;
}

comptime {
    for (functions) |f| {
        // The two per-slot tables describe the same slots. Parallel
        // arrays are only safe when they cannot disagree.
        if (f.arity.fixed.len != f.coercion.fixed.len) {
            @compileError(f.name ++ ": arity.fixed and coercion.fixed disagree on slot count");
        }
        if (f.arity.rest.len != f.coercion.rest.len) {
            @compileError(f.name ++ ": arity.rest and coercion.rest disagree on slot count");
        }
        if (f.arity.max == null and f.arity.rest.len == 0) {
            @compileError(f.name ++ ": unbounded arity with no repeating slot");
        }
        // A form the evaluator does not defer must not claim a lazy
        // slot, and a form it does defer must not carry an impl the
        // dispatcher would call eagerly.
        const has_lazy = blk: {
            for (f.arity.fixed) |l| if (l == .lazy) break :blk true;
            for (f.arity.rest) |l| if (l == .lazy) break :blk true;
            break :blk false;
        };
        if (f.form == .plain) {
            if (has_lazy) @compileError(f.name ++ ": plain form with a lazy slot");
            if (f.impl == null) @compileError(f.name ++ ": plain form without an impl");
        } else {
            if (!has_lazy) @compileError(f.name ++ ": deferring form with no lazy slot");
            if (f.impl != null) @compileError(f.name ++ ": deferring form must not carry an impl");
        }
    }
}

// ─── implementations ─────────────────────────────────────────────

fn fnTrue(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    _ = args;
    return Value.boolean(true);
}

fn fnFalse(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    _ = args;
    return Value.boolean(false);
}

fn fnNa(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    _ = args;
    return Value.err(.na);
}

fn fnRand(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = args;
    return Value.num(try ctx.draw());
}

fn fnSqrt(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    // The `.number` class already coerced, and `.propagate` already
    // returned on an error, so this is a number.
    const n = args[0].scalar.number;
    // Excel's answer for a negative radicand is `#NUM!`, not `#VALUE!`
    // and not a NaN — N4a has no room for one.
    if (n < 0) return Value.err(.num);
    return Value.num(@sqrt(n));
}

// ── M4d / F1a-2: the numeric implementations ──
//
// Three rules hold across every one of them, so they are stated here
// once instead of fifteen times.
//
// **A number leaves through `fromArithmetic`, never `fromNumber`.** N4a
// says a non-finite result is not a value; `fromNumber` *asserts*
// finiteness, so `EXP(1000)` through it is a panic, and through
// `fromArithmetic` it is `#NUM!` — Excel's own answer, and the same one
// under both rule tables because §5.4 gives the two modes one value
// domain.
//
// **The fidelity mode enters in exactly one place.** N2's zero-snap is
// additive-scope only, so it never applies here. N3's signed-zero policy
// applies at *publication*, so a `-0` a truncation produces travels
// intact and `value.publish` normalizes it under `.excel`. What the mode
// does decide inside this batch is which decimal value is being operated
// on — see `decimalView`.
//
// **The dispatcher has already coerced and propagated.** A `.number`
// slot arrives as a finite `.number` scalar or the implementation was
// never reached, so these functions assert that instead of re-deriving
// it (§5.3b's coercion is the table's job, §5.3c's first-error-wins is
// `propagateAndInvoke`'s).

/// Read a `.number`-classed slot. The assertions are the contract with
/// the table above stated where it is used: change a slot's class and
/// this fires immediately rather than producing a quietly wrong number.
fn numArg(args: []const Value, i: usize) f64 {
    const s = args[i].scalar;
    assert(s == .number);
    assert(std.math.isFinite(s.number));
    return s.number;
}

/// The one way a computed number leaves this batch.
fn arith(x: f64) Value {
    return .{ .scalar = value.ScalarValue.fromArithmetic(x) };
}

/// The value a fidelity mode considers `n` to *be*.
///
/// `.excel` reads the 15 significant digits N1a keeps, `.ieee` reads the
/// binary64 itself — `literal_significant_digits` is `null` there
/// precisely so this is a no-op. It is why `ROUND(2.675, 2)` is `2.68`
/// in one mode and `2.67` in the other: 2.675 is really
/// 2.67499999999999982, and only one of the two modes is looking at that.
fn decimalView(rules: value.FpRules, n: f64) f64 {
    const sig = rules.literal_significant_digits orelse return n;
    return value.roundToSignificantDigits(n, sig);
}

const RoundMode = enum {
    /// ROUND — half away from zero.
    half_away,
    /// ROUNDUP — away from zero.
    away,
    /// ROUNDDOWN and TRUNC — toward zero.
    toward,
};

/// `x · 10^d`, split so no *intermediate* leaves binary64's range even
/// where `10^d` alone would. `roundAt`'s guards bound the result; this
/// keeps the journey to it representable too.
fn scaleByPowerOfTen(x: f64, d: f64) f64 {
    assert(@abs(d) < 400); // `roundAt` bounds `d` well inside this
    var acc = x;
    var left = d;
    while (left > 300) : (left -= 300) acc *= 1e300;
    while (left < -300) : (left += 300) acc *= 1e-300;
    return acc * std.math.pow(f64, 10, left);
}

/// The shared body of ROUND / ROUNDUP / ROUNDDOWN / TRUNC.
///
/// Excel rounds at a **decimal** place and binary64 has none, so the
/// implementation is scale → round → unscale. Two things make that more
/// than three lines.
///
/// **The scale factor need not be representable.** `10^d` overflows
/// above `d = 308` and underflows below `d = -324`, while `d` itself
/// arrives as an arbitrary f64 the caller typed. Both extremes are
/// decided *before* any scaling, by comparing the requested place with
/// the value's own decimal exponent: a place below the last significant
/// digit cannot change the value, and a place well above the leading one
/// removes all of them. What is left in between is bounded —
/// `|n·10^d| < 10^17` by construction — so the scaling never has to
/// represent a quantity binary64 cannot hold.
///
/// **The modes disagree about half-way cases**, through `decimalView`
/// and nowhere else.
fn roundAt(rules: value.FpRules, n: f64, digits: f64, mode: RoundMode) value.ScalarValue {
    assert(std.math.isFinite(n) and std.math.isFinite(digits));
    // Zero has no significant digit to round at any place. Returning `n`
    // rather than a literal 0 keeps a `-0` argument's sign, which is a
    // value under `ieee_fp_rules_v1`.
    if (n == 0) return value.ScalarValue.fromNumber(n);

    // Excel truncates the digit count toward zero rather than rounding
    // it: `ROUND(x, 2.9)` is `ROUND(x, 2)`.
    const d = std.math.trunc(digits);
    // The decimal exponent of the leading significant digit.
    const e = @floor(@log10(@abs(n)));

    // Below the last significant digit: binary64 carries at most 17 of
    // them, so there is nothing left down there to round away.
    if (d >= 17 - e) return value.ScalarValue.fromNumber(n);

    // Two or more decades above the leading digit: `|n| ≤ 10^(e+1)` and
    // the place is `10^(-d) ≥ 10^(e+2)`, so the scaled magnitude is at
    // most 0.1 and all three modes answer without scaling anything.
    if (d + e <= -2) {
        return switch (mode) {
            // `copysign` rather than a bare zero: `ROUNDDOWN(-1, -100)`
            // is `-0` before publication — preserved by `.ieee`,
            // normalized by `.excel`.
            .half_away, .toward => value.ScalarValue.fromNumber(std.math.copysign(@as(f64, 0), n)),
            // Away from zero at a place that large overflows, and N4a
            // has an answer for that. Guarded rather than computed,
            // because `10^(-d)` is the one power of ten here that a
            // caller can push past the representable range.
            .away => if (-d > 308)
                value.ScalarValue.errorOf(.num)
            else
                value.ScalarValue.fromArithmetic(
                    std.math.copysign(std.math.pow(f64, 10, -d), n),
                ),
        };
    }

    const scaled = decimalView(rules, scaleByPowerOfTen(n, d));
    const placed = switch (mode) {
        // Zig's `@round` is half-away-from-zero, which is Excel's rule.
        .half_away => @round(scaled),
        .away => std.math.copysign(@ceil(@abs(scaled)), scaled),
        .toward => std.math.trunc(scaled),
    };
    return value.ScalarValue.fromArithmetic(scaleByPowerOfTen(placed, -d));
}

fn fnAbs(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    // `@abs(-0.0)` is `+0.0`, which is the answer in both modes: the
    // absolute value of a signed zero has no sign left to preserve.
    return arith(@abs(numArg(args, 0)));
}

fn fnSign(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const n = numArg(args, 0);
    // `-0 == 0` is true, so a negative zero answers 0: SIGN reports the
    // sign of a quantity, and the quantity is zero.
    if (n > 0) return Value.num(1);
    if (n < 0) return Value.num(-1);
    return Value.num(0);
}

fn fnInt(ctx: CallCtx, args: []const Value) FnError!Value {
    // Floor, not truncation: `INT(-2.5)` is `-3` where `TRUNC(-2.5)` is
    // `-2`. The two functions existing separately is the reason to say
    // which is which.
    return arith(@floor(decimalView(ctx.rules(), numArg(args, 0))));
}

fn fnRound(ctx: CallCtx, args: []const Value) FnError!Value {
    return .{ .scalar = roundAt(ctx.rules(), numArg(args, 0), numArg(args, 1), .half_away) };
}

fn fnRoundUp(ctx: CallCtx, args: []const Value) FnError!Value {
    return .{ .scalar = roundAt(ctx.rules(), numArg(args, 0), numArg(args, 1), .away) };
}

fn fnRoundDown(ctx: CallCtx, args: []const Value) FnError!Value {
    return .{ .scalar = roundAt(ctx.rules(), numArg(args, 0), numArg(args, 1), .toward) };
}

fn fnTrunc(ctx: CallCtx, args: []const Value) FnError!Value {
    // The digit count is optional and 0 when omitted, which is the only
    // thing separating `TRUNC(x)` from `ROUNDDOWN(x, 0)` — a fixture
    // states that equivalence rather than leaving it to be inferred.
    const digits = if (args.len >= 2) numArg(args, 1) else 0;
    return .{ .scalar = roundAt(ctx.rules(), numArg(args, 0), digits, .toward) };
}

fn fnMod(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const n = numArg(args, 0);
    const d = numArg(args, 1);
    // Excel's answer for a zero divisor, and the reason this is not
    // `@mod`: that builtin has no defined result here.
    if (d == 0) return Value.err(.div0);
    // §5.4's N4 names MOD's **sign** rule as a per-function quirk, and
    // names only that: the result takes the DIVISOR's sign, so
    // `MOD(-5,3)` is 1 and `MOD(5,-3)` is -1. That is floored modulus,
    // written out rather than delegated so the overflow stays visible —
    // an extreme ratio sends `d · floor(n/d)` to infinity, and N4a
    // answers `#NUM!`. The quotient is deliberately NOT read through
    // `decimalView`: N4 scopes MOD's quirk to the sign, and widening it
    // here would be inventing an Excel behaviour no manifest recorded.
    return arith(n - d * @floor(n / d));
}

fn fnPower(ctx: CallCtx, args: []const Value) FnError!Value {
    // Match ^ even when another operation consumes this intermediate.
    return .{ .scalar = value.arithmetic(ctx.rules(), std.math.pow(f64, numArg(args, 0), numArg(args, 1))) };
}

fn fnExp(ctx: CallCtx, args: []const Value) FnError!Value {
    return .{ .scalar = value.arithmetic(ctx.rules(), @exp(numArg(args, 0))) };
}

fn fnLn(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const n = numArg(args, 0);
    // The whole non-positive half is out of domain, zero included:
    // `LN(0)` is `#NUM!` and not `-∞`, because N4a has no room for one.
    if (n <= 0) return Value.err(.num);
    return arith(@log(n));
}

fn fnLog10(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const n = numArg(args, 0);
    if (n <= 0) return Value.err(.num);
    return arith(@log10(n));
}

fn fnLog(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const n = numArg(args, 0);
    if (n <= 0) return Value.err(.num);
    // The base is optional and 10 when omitted, which makes `LOG(x)` and
    // `LOG10(x)` one operation under two spellings.
    const base = if (args.len >= 2) numArg(args, 1) else 10;
    if (base <= 0) return Value.err(.num);
    // Base 1 divides by `LN(1)`, and that failure is spelled `#DIV/0!`
    // rather than `#NUM!` — the one place this family answers with
    // something other than a domain error, which is why it is its own
    // line and its own fixture.
    if (base == 1) return Value.err(.div0);
    // The two bases with an exact primitive get it: `LOG(8,2)` is 3 and
    // `LOG(100,10)` is 2 exactly, where `@log(8)/@log(2)` is under no
    // obligation to be.
    if (base == 10) return arith(@log10(n));
    if (base == 2) return arith(@log2(n));
    return arith(@log(n) / @log(base));
}

fn fnPi(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    _ = args;
    // The binary64 nearest π. Excel documents 15 digits and stores this
    // same double, so there is nothing to round.
    return Value.num(std.math.pi);
}

fn fnRandBetween(ctx: CallCtx, args: []const Value) FnError!Value {
    const bottom = numArg(args, 0);
    const top = numArg(args, 1);
    // Non-integer bounds move INWARD — ceil the bottom, floor the top.
    // The alternative reading, truncating both toward zero, lets
    // `RANDBETWEEN(1.5, 3.5)` answer 1, a value outside the interval the
    // caller wrote. No committed manifest decides this, so the fixture
    // ships `spec_pinned` and pins the invariant a reader can check
    // instead: every result lies within `[bottom, top]`.
    const lo = @ceil(bottom);
    const hi = @floor(top);
    // Excel's answer for an empty range, including a range that is only
    // empty after the bounds moved in.
    if (lo > hi) return Value.err(.num);

    // ONE draw, always. A rejection sampler would be exactly uniform and
    // would draw a data-dependent number of times — which would make the
    // draw counter, the instrument every §5.6d KAT is built on, unable
    // to state anything. Scaling a single draw is off perfect uniformity
    // by at most one part in 2^53.
    const span = hi - lo + 1;
    if (!std.math.isFinite(span)) return Value.err(.num);
    const u = try ctx.draw();
    assert(u >= 0 and u < 1);
    // `@min` covers the one case scaling cannot: a draw just under 1
    // against a span large enough for the product to round up to it.
    return arith(@min(hi, lo + @floor(u * span)));
}

fn fnNot(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return Value.boolean(!args[0].scalar.boolean);
}

fn fnIsError(ctx: CallCtx, args: []const Value) FnError!Value {
    return Value.boolean(try observedScalar(ctx, args[0]) == .err);
}

fn fnIsNumber(ctx: CallCtx, args: []const Value) FnError!Value {
    return Value.boolean(try observedScalar(ctx, args[0]) == .number);
}

/// Whether an error value is `#N/A` — asked by **spelling**, not by
/// enum tag. `ErrorValue` has two arms and only one of them carries a
/// `KnownError`; matching on the tag alone would answer FALSE for an
/// `#N/A` that reached us through the extensible-literal rule as a rich
/// spelling. `ISNA` is a question about the error a user sees, and what
/// they see is the spelling.
fn isNaError(s: value.ScalarValue) bool {
    if (s != .err) return false;
    return std.mem.eql(u8, s.err.spelling(), value.KnownError.na.spelling());
}

fn fnIsErr(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = try observedScalar(ctx, args[0]);
    // Every error except `#N/A` — the one distinction that makes `ISERR`
    // a separate function from `ISERROR` rather than a synonym.
    return Value.boolean(s == .err and !isNaError(s));
}

fn fnIsNa(ctx: CallCtx, args: []const Value) FnError!Value {
    return Value.boolean(isNaError(try observedScalar(ctx, args[0])));
}

fn fnIsLogical(ctx: CallCtx, args: []const Value) FnError!Value {
    return Value.boolean(try observedScalar(ctx, args[0]) == .boolean);
}

fn fnIsText(ctx: CallCtx, args: []const Value) FnError!Value {
    // `""` is text and a blank cell is not — the same three-way split
    // `COUNTA`, `COUNTBLANK`, and `ISBLANK` are built on.
    return Value.boolean(try observedScalar(ctx, args[0]) == .text);
}

/// `N(value)` — Excel's own conversion table, which is **not** the
/// `.number` coercion class: a number is itself, `TRUE`/`FALSE` are 1
/// and 0, an error is the error, and *everything else* — text numeric
/// or not, and blank — is 0. `N("7")` is 0; the numeric class would say
/// 7, and that is the whole reason this slot is `.value_any`.
fn fnN(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = try observedScalar(ctx, args[0]);
    return switch (s) {
        .number => |n| Value.num(n),
        .boolean => |b| Value.num(if (b) 1 else 0),
        .err => .{ .scalar = s },
        .text, .blank => Value.num(0),
    };
}

/// `T(value)` — the mirror of `N`: text is itself, an error is the
/// error, everything else is `""`. A number does NOT format; `T(1)` is
/// `""`, not `"1"`.
fn fnT(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = try observedScalar(ctx, args[0]);
    return switch (s) {
        .text => .{ .scalar = s },
        .err => .{ .scalar = s },
        .number, .boolean, .blank => .{ .scalar = .{ .text = "" } },
    };
}

/// `TEXT(value, format)` — numfmt_v1's evaluator caller (M8a). The
/// value slot reads `.value_any` for N's reason: a number must reach
/// the format as a number. What the grammar refuses, TEXT refuses on
/// the SAME plane — `[$-40C]` is locale-sensitive input here exactly
/// as it would be at the cell seam, never a fabricated `#VALUE!`. The
/// one `#VALUE!` TEXT does produce is Excel's own: a serial outside
/// the date domain under date tokens.
fn fnText(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = try observedScalar(ctx, args[0]);
    if (s == .err) return .{ .scalar = s };

    const a = ctx.arena();
    const parsed = switch (try numfmt.parse(a, textArg(args, 1))) {
        .ok => |f| f,
        .refused => |r| return switch (r.planeTwo()) {
            .FormulaLimitExceeded => error.LimitExceeded,
            .FormulaLocaleSensitiveInput => error.LocaleSensitiveInput,
            .FormulaMalformedInput => error.MalformedInput,
            else => unreachable, // numfmt raises exactly three planes
        },
    };
    const v: numfmt.RenderValue = switch (s) {
        .number => |n| .{ .number = n },
        .text => |t| .{ .text = t },
        .boolean => |b| .{ .boolean = b },
        // A blank formats as the number 0 — `TEXT(A1,"0")` over empty
        // A1 answers "0", the §5.3b numeric column's reading.
        .blank => .{ .number = 0 },
        .err => unreachable, // propagated above
    };
    const out = numfmt.render(a, &parsed, v, .{ .date_system = ctx.dateSystem() }) catch |e| switch (e) {
        error.OutOfMemory => return error.OutOfMemory,
        error.SerialOutOfRange => return Value.err(.value),
    };
    return .{ .scalar = .{ .text = out } };
}

fn fnIsBlank(ctx: CallCtx, args: []const Value) FnError!Value {
    switch (args[0]) {
        .reference => |r| {
            const area = r.single() orelse return Value.err(.value);
            if (!area.isSingleCell()) return Value.err(.value);
            // Through the class, not through `cellValue`: `ISBLANK` and
            // `COUNTBLANK` must answer from the same merged view, and
            // the class is what makes them differ about `=""`.
            const blanks = try ctx.ev.readBlankCount(area, .isblank_class);
            return Value.boolean(blanks == 1);
        },
        .missing_arg => return Value.boolean(true),
        .scalar => |s| return Value.boolean(s == .blank),
        .array => |m| return Value.boolean(m.topLeft() == .blank),
    }
}

/// What an `observe`-class predicate sees. A reference dereferences; an
/// array reduces to its top-left, which is the §5.3b row for an array in
/// a scalar context.
fn observedScalar(ctx: CallCtx, v: Value) FnError!value.ScalarValue {
    return switch (v) {
        .scalar => |s| s,
        .missing_arg => .blank,
        .array => |m| m.topLeft(),
        .reference => |r| blk: {
            const area = r.single() orelse break :blk value.ScalarValue.errorOf(.value);
            if (!area.isSingleCell()) break :blk value.ScalarValue.errorOf(.value);
            break :blk try ctx.ev.readCell(area.topLeft());
        },
    };
}

// ── aggregate walking ──

/// Visit every scalar an argument list contributes, telling the visitor
/// whether each arrived directly or through a range/array — the
/// distinction the `via range` column of §5.3b turns on, and the reason
/// `SUM(TRUE)` is 1 while `SUM(A1)` with `A1=TRUE` is 0.
///
/// Unoccupied cells are not visited: every aggregate class in the matrix
/// skips or ignores a blank found in a range, so materialising 1 048 576
/// of them would change nothing but the running time.
fn visitArgs(ctx: CallCtx, args: []const Value, acc: anytype) FnError!void {
    for (args) |a| switch (a) {
        .missing_arg => {
            if (!try acc.visit(.blank, false)) return;
        },
        .scalar => |s| {
            if (!try acc.visit(s, false)) return;
        },
        .array => |m| for (m.cells) |s| {
            if (!try acc.visit(s, true)) return;
        },
        .reference => |r| for (r.areas) |area| {
            var it = try ctx.ev.readRange(area);
            while (try it.next()) |e| {
                if (!try acc.visit(e.value, true)) return;
            }
        },
    };
}

fn fnSum(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldNumbers(ctx, args, false);
}
fn fnProduct(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldNumbers(ctx, args, true);
}
fn foldNumbers(ctx: CallCtx, args: []const Value, product: bool) FnError!Value {
    const Acc = struct {
        ctx: CallCtx,
        total: f64 = 0,
        product: bool,
        seen: bool = false,
        failed: ?value.ScalarValue = null,

        fn visit(self: *@This(), s: value.ScalarValue, via_range: bool) FnError!bool {
            if (s == .err) {
                // `SUM` propagates, including from inside a range — and
                // the first error in §5.6a's iteration order is the one
                // that wins.
                self.failed = s;
                return false;
            }
            const n: f64 = if (via_range) blk: {
                // Text and booleans found in a range are ignored; numeric
                // text is NOT coerced (Excel's rule, §5.3b).
                if (s != .number) return true;
                break :blk s.number;
            } else switch (value.coerceToNumber(s, self.ctx.fidelity(), .function_arg)) {
                .number => |n| n,
                .value => |v| {
                    self.failed = v;
                    return false;
                },
                .locale_refusal => return error.LocaleSensitiveInput,
            };
            const r = if (self.product) value.multiply(self.ctx.rules(), if (self.seen) self.total else 1, n) else value.addSub(self.ctx.rules(), self.total, n, .add);
            if (r == .err) {
                // An overflowing running total is `#NUM!`, and it stops
                // the fold rather than saturating quietly.
                self.failed = r;
                return false;
            }
            self.total = r.number;
            self.seen = true;
            return true;
        }
    };
    var acc: Acc = .{ .ctx = ctx, .product = product };
    try visitArgs(ctx, args, &acc);
    if (acc.failed) |f| return .{ .scalar = f };
    return .{ .scalar = value.ScalarValue.fromArithmetic(acc.total) };
}

fn fnSin(ctx: CallCtx, args: []const Value) FnError!Value {
    return .{ .scalar = value.arithmetic(ctx.rules(), @sin(numArg(args, 0))) };
}

fn fnVstack(ctx: CallCtx, args: []const Value) FnError!Value {
    return stack(ctx, args, true);
}
fn fnHstack(ctx: CallCtx, args: []const Value) FnError!Value {
    return stack(ctx, args, false);
}

fn gridShape(arg: Value) ?value.Shape {
    return switch (arg) {
        .array => |m| .{ .rows = m.rows, .cols = m.cols },
        .reference => |r| blk: {
            const shape = (r.single() orelse return null).shape();
            break :blk .{ .rows = shape.rows, .cols = shape.cols };
        },
        else => .{ .rows = 1, .cols = 1 },
    };
}

fn stack(ctx: CallCtx, args: []const Value, vertical: bool) FnError!Value {
    var height: u32 = 0;
    var width: u32 = 0;
    for (args) |arg| {
        const g = gridShape(arg) orelse return Value.err(.value);
        height = if (vertical) try checkedExtent(height, g.rows) else @max(height, g.rows);
        width = if (vertical) @max(width, g.cols) else try checkedExtent(width, g.cols);
    }
    var out = try ctx.ev.newMatrix(height, width);
    var offset: u32 = 0;
    for (args) |arg| {
        const g = (try gridOf(ctx, arg)) orelse return Value.err(.value);
        var r: u32 = 0;
        while (r < (if (vertical) g.rows else height)) : (r += 1) {
            var c: u32 = 0;
            while (c < (if (vertical) width else g.cols)) : (c += 1) {
                const x = if (r < g.rows and c < g.cols) gridCell(g, r, c) else Value.err(.na).scalar;
                out.set(if (vertical) offset + r else r, if (vertical) c else offset + c, x);
            }
        }
        offset += if (vertical) g.rows else g.cols;
    }
    return .{ .array = out };
}

fn checkedExtent(a: u32, b: u32) FnError!u32 {
    return std.math.add(u32, a, b) catch return error.LimitExceeded;
}

fn gridCell(g: Grid, r: u32, c: u32) value.ScalarValue {
    const x = g.at(r, c);
    return if (x == .blank) .{ .number = 0 } else x;
}

fn axisArg(ctx: CallCtx, arg: Value) FnError!?i64 {
    const shape = gridShape(arg) orelse return null;
    if (shape.cols != 1 or shape.rows != 1) return null;
    const g = (try gridOf(ctx, arg)) orelse return null;
    if (g.cols != 1 or g.rows != 1) return null;
    return truncArg(.{ .scalar = g.at(0, 0) });
}

const AxisSlice = struct { start: u32 = 0, len: u32 };
fn axisSlice(size: u32, n: i64, drop: bool) AxisSlice {
    const k: u32 = @intCast(@min(@abs(n), size));
    if (drop) return .{ .start = if (n < 0) 0 else k, .len = size - k };
    return .{ .start = if (n < 0) size - k else 0, .len = k };
}

fn fnTake(ctx: CallCtx, args: []const Value) FnError!Value {
    return sliceGrid(ctx, args, false);
}
fn fnDrop(ctx: CallCtx, args: []const Value) FnError!Value {
    return sliceGrid(ctx, args, true);
}
fn sliceGrid(ctx: CallCtx, args: []const Value, drop: bool) FnError!Value {
    const g = (try gridOf(ctx, args[0])) orelse return Value.err(.value);
    var axes = [_]AxisSlice{ .{ .len = g.rows }, .{ .len = g.cols } };
    for (args[1..], 0..) |arg, i| {
        if (arg == .missing_arg) continue;
        if (arg == .scalar and arg.scalar == .err) return arg;
        const n = (try axisArg(ctx, arg)) orelse return Value.err(.value);
        axes[i] = axisSlice(axes[i].len, n, drop);
    }
    if (axes[0].len == 0 or axes[1].len == 0) return error.EmptyMatrix;
    var out = try ctx.ev.newMatrix(axes[0].len, axes[1].len);
    var r: u32 = 0;
    while (r < out.rows) : (r += 1) {
        var c: u32 = 0;
        while (c < out.cols) : (c += 1) out.set(r, c, gridCell(g, axes[0].start + r, axes[1].start + c));
    }
    return .{ .array = out };
}

fn fnChoosecols(ctx: CallCtx, args: []const Value) FnError!Value {
    const g = (try gridOf(ctx, args[0])) orelse return Value.err(.value);
    var out = try ctx.ev.newMatrix(g.rows, @intCast(args.len - 1));
    for (args[1..], 0..) |arg, i| {
        if (arg == .scalar and arg.scalar == .err) return arg;
        const n = (try axisArg(ctx, arg)) orelse return Value.err(.value);
        if (n == 0 or @abs(n) > g.cols) return Value.err(.value);
        const col: u32 = @intCast(if (n < 0) @as(i64, g.cols) + n else n - 1);
        var r: u32 = 0;
        while (r < g.rows) : (r += 1) out.set(r, @intCast(i), gridCell(g, r, col));
    }
    return .{ .array = out };
}

fn fnCount(ctx: CallCtx, args: []const Value) FnError!Value {
    const Acc = struct {
        ctx: CallCtx,
        n: f64 = 0,

        fn visit(self: *@This(), s: value.ScalarValue, via_range: bool) FnError!bool {
            if (via_range) {
                // Numbers only. An error in a range is neither counted
                // nor propagated — §5.3c names `COUNT` specifically.
                if (s == .number) self.n += 1;
                return true;
            }
            // A direct argument coerces, so `COUNT("1")` is 1. A direct
            // error is still not a number and still does not propagate.
            switch (value.coerceToNumber(s, self.ctx.fidelity(), .function_arg)) {
                .number => self.n += 1,
                .value, .locale_refusal => {},
            }
            return true;
        }
    };
    var acc: Acc = .{ .ctx = ctx };
    try visitArgs(ctx, args, &acc);
    return Value.num(acc.n);
}

fn fnCountA(ctx: CallCtx, args: []const Value) FnError!Value {
    const Acc = struct {
        n: f64 = 0,

        fn visit(self: *@This(), s: value.ScalarValue, via_range: bool) FnError!bool {
            _ = via_range;
            // Everything that is not a true blank, which includes error
            // values and includes `""` — the three-way split that makes
            // `COUNTA`, `COUNTBLANK`, and `ISBLANK` disagree on purpose.
            if (s != .blank) self.n += 1;
            return true;
        }
    };
    var acc: Acc = .{};
    try visitArgs(ctx, args, &acc);
    return Value.num(acc.n);
}

fn fnCountBlank(ctx: CallCtx, args: []const Value) FnError!Value {
    const r = switch (args[0]) {
        .reference => |r| r,
        else => return Value.err(.value),
    };
    var total: u64 = 0;
    for (r.areas) |area| {
        total += try ctx.ev.readBlankCount(area, .countblank_class);
    }
    return Value.num(@floatFromInt(total));
}

fn fnAverage(ctx: CallCtx, args: []const Value) FnError!Value {
    const Acc = struct {
        ctx: CallCtx,
        total: f64 = 0,
        n: f64 = 0,
        failed: ?value.ScalarValue = null,

        fn visit(self: *@This(), s: value.ScalarValue, via_range: bool) FnError!bool {
            if (s == .err) {
                self.failed = s;
                return false;
            }
            // `SUM`'s split exactly: a range contributes numbers only,
            // a direct argument coerces. The denominator follows the
            // numerator, which is why `AVERAGE(1,)` is 0.5 and not 1.
            const x: f64 = if (via_range) blk: {
                if (s != .number) return true;
                break :blk s.number;
            } else switch (value.coerceToNumber(s, self.ctx.fidelity(), .function_arg)) {
                .number => |n| n,
                .value => |v| {
                    self.failed = v;
                    return false;
                },
                .locale_refusal => return error.LocaleSensitiveInput,
            };
            const r = value.addSub(self.ctx.rules(), self.total, x, .add);
            if (r == .err) {
                self.failed = r;
                return false;
            }
            self.total = r.number;
            self.n += 1;
            return true;
        }
    };
    var acc: Acc = .{ .ctx = ctx };
    try visitArgs(ctx, args, &acc);
    if (acc.failed) |f| return .{ .scalar = f };
    // Nothing numeric anywhere is `#DIV/0!`, spelled by the division
    // rather than tested for: an average of nothing IS a division by
    // zero, and routing it through `divide` keeps one answer for it.
    return .{ .scalar = value.divide(ctx.rules(), acc.total, acc.n) };
}

const Extreme = enum { min, max };

/// `MIN` and `MAX` — outside `collation_v1`'s comparator by §5.4b,
/// because they never compare text: a direct text argument coerces or
/// is `#VALUE!`, text found in a range is ignored, and no numbers
/// anywhere is 0 rather than an error.
fn foldExtreme(ctx: CallCtx, args: []const Value, mode: Extreme) FnError!Value {
    const Acc = struct {
        ctx: CallCtx,
        mode: Extreme,
        best: ?f64 = null,
        failed: ?value.ScalarValue = null,

        fn visit(self: *@This(), s: value.ScalarValue, via_range: bool) FnError!bool {
            if (s == .err) {
                self.failed = s;
                return false;
            }
            const x: f64 = if (via_range) blk: {
                if (s != .number) return true;
                break :blk s.number;
            } else switch (value.coerceToNumber(s, self.ctx.fidelity(), .function_arg)) {
                .number => |n| n,
                .value => |v| {
                    self.failed = v;
                    return false;
                },
                .locale_refusal => return error.LocaleSensitiveInput,
            };
            const cur = self.best orelse {
                self.best = x;
                return true;
            };
            // Deliberately not `@min`/`@max`: those are IEEE
            // minNum/maxNum, which treat `-0` and `+0` as
            // interchangeable and would decide — silently, and in
            // whichever direction the hardware felt like — the one case
            // N3 makes observable between the two rule tables.
            const take = switch (self.mode) {
                .min => x < cur,
                .max => x > cur,
            };
            if (take) self.best = x;
            return true;
        }
    };
    var acc: Acc = .{ .ctx = ctx, .mode = mode };
    try visitArgs(ctx, args, &acc);
    if (acc.failed) |f| return .{ .scalar = f };
    return .{ .scalar = value.ScalarValue.fromArithmetic(acc.best orelse 0) };
}

fn fnMin(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldExtreme(ctx, args, .min);
}

fn fnMax(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldExtreme(ctx, args, .max);
}

fn fnSumProduct(ctx: CallCtx, args: []const Value) FnError!Value {
    const grids = try ctx.arena().alloc(Grid, args.len);
    for (args, grids) |a, *g| g.* = (try gridOf(ctx, a)) orelse return Value.err(.value);

    // Excel requires identical dimensions here and does not broadcast:
    // `SUMPRODUCT(A1:A3, 2)` is `#VALUE!`, not three doubled cells.
    const rows = grids[0].rows;
    const cols = grids[0].cols;
    for (grids[1..]) |g| {
        if (g.rows != rows or g.cols != cols) return Value.err(.value);
    }

    // Errors first, argument by argument and row-major within each —
    // §5.6a's iteration order, which is the order `SUM` propagates in.
    // Folding this into the product loop below would have made the
    // answer depend on position instead of on declaration order.
    for (grids) |g| {
        var r: u32 = 0;
        while (r < rows) : (r += 1) {
            var c: u32 = 0;
            while (c < cols) : (c += 1) {
                const s = g.at(r, c);
                if (s == .err) return .{ .scalar = s };
            }
        }
    }

    var total: f64 = 0;
    var r: u32 = 0;
    while (r < rows) : (r += 1) {
        var c: u32 = 0;
        while (c < cols) : (c += 1) {
            var product: f64 = 1;
            for (grids) |g| {
                const s = g.at(r, c);
                // Anything that is not a number contributes zero — the
                // array rule, and the reason `SUMPRODUCT({TRUE})` is 0
                // where `SUM(TRUE)` is 1.
                const x: f64 = if (s == .number) s.number else 0;
                const p = value.multiply(ctx.rules(), product, x);
                if (p == .err) return .{ .scalar = p };
                product = p.number;
            }
            const t = value.addSub(ctx.rules(), total, product, .add);
            if (t == .err) return .{ .scalar = t };
            total = t.number;
        }
    }
    return .{ .scalar = value.ScalarValue.fromArithmetic(total) };
}

const LogicalFold = enum { all, any };

fn foldLogical(ctx: CallCtx, args: []const Value, mode: LogicalFold) FnError!Value {
    const Acc = struct {
        result: bool,
        mode: LogicalFold,
        seen: bool = false,
        failed: ?value.ScalarValue = null,

        fn visit(self: *@This(), s: value.ScalarValue, via_range: bool) FnError!bool {
            if (s == .err) {
                self.failed = s;
                return false;
            }
            const b: bool = switch (s) {
                .boolean => |v| v,
                .number => |n| n != 0,
                // Text and blanks are ignored in ranges; a direct text
                // argument is `#VALUE!`.
                .text => {
                    if (via_range) return true;
                    self.failed = value.ScalarValue.errorOf(.value);
                    return false;
                },
                .blank => return true,
                .err => unreachable,
            };
            self.seen = true;
            switch (self.mode) {
                .all => self.result = self.result and b,
                .any => self.result = self.result or b,
            }
            return true;
        }
    };
    var acc: Acc = .{ .result = mode == .all, .mode = mode };
    try visitArgs(ctx, args, &acc);
    if (acc.failed) |f| return .{ .scalar = f };
    // No logical value anywhere is `#VALUE!`, not a silent TRUE.
    if (!acc.seen) return Value.err(.value);
    return Value.boolean(acc.result);
}

fn fnAnd(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldLogical(ctx, args, .all);
}

fn fnOr(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldLogical(ctx, args, .any);
}

/// `IFS(cond1, val1, …)` — **eager**. Every arm has already been
/// evaluated by the time this runs, which is exactly what Excel does and
/// what makes the difference observable through volatile draws.
fn fnIfs(ctx: CallCtx, args: []const Value) FnError!Value {
    var i: usize = 0;
    while (i + 1 < args.len) : (i += 2) {
        const cond = try observedScalar(ctx, args[i]);
        switch (try ctx.ev.toLogical(cond)) {
            .b => |b| if (b) return args[i + 1],
            .err => |e| return .{ .scalar = e },
        }
    }
    // Excel's answer when nothing matched.
    return Value.err(.na);
}

/// `SWITCH(expr, match1, result1, …, [default])` — also eager.
fn fnSwitch(ctx: CallCtx, args: []const Value) FnError!Value {
    const subject = try observedScalar(ctx, args[0]);
    if (subject == .err) return .{ .scalar = subject };

    var i: usize = 1;
    while (i + 1 < args.len) : (i += 2) {
        const candidate = try observedScalar(ctx, args[i]);
        if (candidate == .err) return .{ .scalar = candidate };
        if ((try ctx.ev.compare(subject, candidate)) == .eq) return args[i + 1];
    }
    // A trailing odd argument is the default.
    if (i < args.len) return args[i];
    return Value.err(.na);
}

// ── criteria functions ──

fn criteriaContext(ctx: CallCtx) criteria.Context {
    return .{
        .allocator = ctx.arena(),
        .collation = ctx.ev.opts.collation,
        .fidelity = ctx.fidelity(),
    };
}

fn singleArea(v: eval.Value) ?env.RangeRef {
    return switch (v) {
        .reference => |r| r.single(),
        else => null,
    };
}

/// `criteria.Error` reaches the evaluator's taxonomy. `BadFold` is the
/// only member without a home there, and it is an injected-fold failure
/// rather than a value outcome.
fn mapCriteriaError(e: anyerror) FnError {
    return switch (e) {
        error.OutOfMemory => error.OutOfMemory,
        error.LocaleSensitiveInput => error.LocaleSensitiveInput,
        error.ShapeMismatch => error.ShapeMismatch,
        error.RefOutOfGrid => error.RefOutOfGrid,
        error.UnknownSheet => error.UnknownSheet,
        else => error.MalformedInput,
    };
}

/// Run one aligned pass. Both `COUNTIF` and `SUMIF` are this call plus a
/// choice of which number to return — which is the point of §5.6a
/// putting the alignment in one place.
fn runScan(
    ctx: CallCtx,
    areas: []const env.RangeRef,
    mode: env.AlignMode,
    criterion: criteria.Criterion,
) FnError!?criteria.ScanResult {
    const cursors = try ctx.arena().alloc(usize, areas.len);
    const scratch = try ctx.arena().alloc(value.ScalarValue, areas.len);
    var out: criteria.ScanResult = .{};
    criteria.scan(
        criteriaContext(ctx),
        ctx.ev.environment,
        areas,
        mode,
        &.{criterion},
        cursors,
        scratch,
        &out,
    ) catch |e| {
        // §5.6a: unequal dimensions under `.require_equal` are `#VALUE!`,
        // a value outcome rather than a refusal.
        if (e == error.ShapeMismatch or e == error.RefOutOfGrid) return null;
        return mapCriteriaError(e);
    };
    return out;
}

fn fnCountIf(ctx: CallCtx, args: []const Value) FnError!Value {
    const area = singleArea(args[0]) orelse return Value.err(.value);
    const criterion = criteria.parse(args[1].scalar, ctx.fidelity()) catch |e| return mapCriteriaError(e);
    const areas = [_]env.RangeRef{area};
    const out = (try runScan(ctx, &areas, .require_equal, criterion)) orelse return Value.err(.value);
    return Value.num(@floatFromInt(out.matched));
}

fn fnSumIf(ctx: CallCtx, args: []const Value) FnError!Value {
    const area = singleArea(args[0]) orelse return Value.err(.value);
    const criterion = criteria.parse(args[1].scalar, ctx.fidelity()) catch |e| return mapCriteriaError(e);

    if (args.len < 3) {
        // Two-argument form: the criteria range is also the sum range.
        const areas = [_]env.RangeRef{area};
        const out = (try runScan(ctx, &areas, .require_equal, criterion)) orelse return Value.err(.value);
        return Value.num(out.numeric_total);
    }
    const sum_area = singleArea(args[2]) orelse return Value.err(.value);
    // §5.6a: the sum range is PROJECTED from its top-left using the
    // criteria range's dimensions. The ranges need not be written the
    // same size, and Excel documents the projection rather than the
    // shape check `*IFS` uses.
    const areas = [_]env.RangeRef{ area, sum_area };
    const out = (try runScan(ctx, &areas, .project_from_first, criterion)) orelse return Value.err(.value);
    return Value.num(out.numeric_total);
}

fn fnAverageIf(ctx: CallCtx, args: []const Value) FnError!Value {
    const area = singleArea(args[0]) orelse return Value.err(.value);
    const criterion = criteria.parse(args[1].scalar, ctx.fidelity()) catch |e| return mapCriteriaError(e);

    const out = if (args.len < 3) blk: {
        const areas = [_]env.RangeRef{area};
        break :blk (try runScan(ctx, &areas, .require_equal, criterion)) orelse
            return Value.err(.value);
    } else blk: {
        const avg_area = singleArea(args[2]) orelse return Value.err(.value);
        // The same projection `SUMIF` uses, and for the same reason
        // (§5.6a): Excel documents the average range as projected from
        // its top-left rather than required to be the same size.
        const areas = [_]env.RangeRef{ area, avg_area };
        break :blk (try runScan(ctx, &areas, .project_from_first, criterion)) orelse
            return Value.err(.value);
    };
    // An average over no matching number is `#DIV/0!`. This is the one
    // place `AVERAGEIF` is not `SUMIF` with a division bolted on: a
    // total of nothing is 0 and an average of nothing is not.
    return .{ .scalar = value.divide(ctx.rules(), out.numeric_total, @floatFromInt(out.numeric_count)) };
}

// ── M7b2: the `*IFS` family ──

/// What a `*IFS` name reads out of the one aligned pass they share.
const IfsFold = enum { count, sum, average, min, max };

/// The family is one function with five folds. Every criterion is
/// parsed once, up front; every range — criteria ranges and, where the
/// fold has one, the aggregation range — goes into ONE `criteria.scan`
/// under `.require_equal` (§5.6a: unequal dimensions are `#VALUE!`, a
/// value outcome). One aligned multi-range pass, never a scan per
/// criteria pair.
fn runIfs(ctx: CallCtx, args: []const Value, fold: IfsFold) FnError!Value {
    const lead: usize = if (fold == .count) 0 else 1;
    // A lone trailing range is an argument list Excel refuses at entry,
    // the same way it refuses a wrong arity — a plane-2 refusal, not a
    // value (§5.3c has no order for arguments that cannot exist).
    if ((args.len - lead) % 2 != 0) return error.MalformedInput;
    const pairs = (args.len - lead) / 2;

    // `criteria.scan` wants the criteria areas first — `areas[0]`
    // supplies the window — and the aggregation area last. Validation
    // still runs in declaration order (§5.3c): the aggregation range is
    // declared first, so its `#VALUE!` wins over a later slot's.
    const areas = try ctx.arena().alloc(env.RangeRef, pairs + lead);
    if (fold != .count) {
        areas[pairs] = singleArea(args[0]) orelse return Value.err(.value);
    }
    const crits = try ctx.arena().alloc(criteria.Criterion, pairs);
    for (0..pairs) |i| {
        areas[i] = singleArea(args[lead + 2 * i]) orelse return Value.err(.value);
        crits[i] = criteria.parse(args[lead + 2 * i + 1].scalar, ctx.fidelity()) catch |e|
            return mapCriteriaError(e);
    }

    const cursors = try ctx.arena().alloc(usize, areas.len);
    const scratch = try ctx.arena().alloc(value.ScalarValue, areas.len);
    var out: criteria.ScanResult = .{};
    criteria.scan(
        criteriaContext(ctx),
        ctx.ev.environment,
        areas,
        .require_equal,
        crits,
        cursors,
        scratch,
        &out,
    ) catch |e| {
        // §5.6a: unequal dimensions under `.require_equal` are
        // `#VALUE!`, a value outcome rather than a refusal.
        if (e == error.ShapeMismatch or e == error.RefOutOfGrid) return Value.err(.value);
        return mapCriteriaError(e);
    };

    return switch (fold) {
        .count => Value.num(@floatFromInt(out.matched)),
        .sum => Value.num(out.numeric_total),
        // `AVERAGEIF`'s rule, verbatim: an average over no matching
        // number is `#DIV/0!`.
        .average => .{ .scalar = value.divide(ctx.rules(), out.numeric_total, @floatFromInt(out.numeric_count)) },
        // …and MIN/MAX over no matching number is 0 — Excel's answer
        // through the `*IFS` door, unlike AVERAGE's.
        .min => Value.num(if (out.numeric_count == 0) 0 else out.numeric_min),
        .max => Value.num(if (out.numeric_count == 0) 0 else out.numeric_max),
    };
}

fn fnSumIfs(ctx: CallCtx, args: []const Value) FnError!Value {
    return runIfs(ctx, args, .sum);
}

fn fnCountIfs(ctx: CallCtx, args: []const Value) FnError!Value {
    return runIfs(ctx, args, .count);
}

fn fnAverageIfs(ctx: CallCtx, args: []const Value) FnError!Value {
    return runIfs(ctx, args, .average);
}

fn fnMinIfs(ctx: CallCtx, args: []const Value) FnError!Value {
    return runIfs(ctx, args, .min);
}

fn fnMaxIfs(ctx: CallCtx, args: []const Value) FnError!Value {
    return runIfs(ctx, args, .max);
}

// ─── M7b3: the F2-stats family (§7) ──────────────────────────────

/// What every stats name reads: the numerics in §5.6a order, or the
/// first error found there. A range contributes numbers only, a direct
/// argument coerces — `SUM`'s split verbatim, which is what makes a
/// text cell invisible to `MEDIAN(E1:E4)` while a direct `MEDIAN("x")`
/// is `#VALUE!`.
const Collected = union(enum) {
    nums: []f64,
    failed: value.ScalarValue,
};

fn collectNumbers(ctx: CallCtx, args: []const Value) FnError!Collected {
    const Acc = struct {
        ctx: CallCtx,
        list: std.ArrayListUnmanaged(f64) = .empty,
        failed: ?value.ScalarValue = null,

        fn visit(self: *@This(), s: value.ScalarValue, via_range: bool) FnError!bool {
            if (s == .err) {
                self.failed = s;
                return false;
            }
            const x: f64 = if (via_range) blk: {
                if (s != .number) return true;
                break :blk s.number;
            } else switch (value.coerceToNumber(s, self.ctx.fidelity(), .function_arg)) {
                .number => |n| n,
                .value => |v| {
                    self.failed = v;
                    return false;
                },
                .locale_refusal => return error.LocaleSensitiveInput,
            };
            try self.list.append(self.ctx.arena(), x);
            return true;
        }
    };
    var acc: Acc = .{ .ctx = ctx };
    try visitArgs(ctx, args, &acc);
    if (acc.failed) |f| return .{ .failed = f };
    return .{ .nums = acc.list.items };
}

/// The ONE ascending sort the order-statistic names share — MEDIAN,
/// PERCENTILE.INC, QUARTILE.INC, LARGE, SMALL and RANK.EQ all read
/// this view; the moment names stop at the collection, and MODE.SNGL
/// keeps the unsorted collection beside a sorted copy because its
/// tie-break is "first seen", not "smallest".
fn sortedNumbers(ctx: CallCtx, args: []const Value) FnError!Collected {
    const c = try collectNumbers(ctx, args);
    if (c == .nums) std.mem.sort(f64, c.nums, {}, std.sort.asc(f64));
    return c;
}

/// First index in sorted `s` not below `x`.
fn lowerIdx(s: []const f64, x: f64) usize {
    var lo: usize = 0;
    var hi: usize = s.len;
    while (lo < hi) {
        const mid = lo + (hi - lo) / 2;
        if (s[mid] < x) lo = mid + 1 else hi = mid;
    }
    return lo;
}

/// First index in sorted `s` above `x`.
fn upperIdx(s: []const f64, x: f64) usize {
    var lo: usize = 0;
    var hi: usize = s.len;
    while (lo < hi) {
        const mid = lo + (hi - lo) / 2;
        if (s[mid] <= x) lo = mid + 1 else hi = mid;
    }
    return lo;
}

/// §5.3c's declaration order for the five fixed-slot names: their
/// collection is a reference slot the dispatcher cannot see an error
/// inside, so the implementations read the collection first and each
/// scalar slot after, in slot order — `lookupPropagate`'s reason,
/// with the opposite verdict on the collection's interior.
fn scalarSlotError(args: []const Value, i: usize) ?value.ScalarValue {
    if (i >= args.len) return null;
    const s = args[i].scalar;
    if (s == .err) return s;
    return null;
}

fn fnMedian(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = switch (try sortedNumbers(ctx, args)) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    if (s.len == 0) return Value.err(.num);
    if (s.len % 2 == 1) return arith(s[s.len / 2]);
    // The even case is an average of two, and it overflows the way an
    // average does — through the addition, to `#NUM!`.
    const sum = value.addSub(ctx.rules(), s[s.len / 2 - 1], s[s.len / 2], .add);
    if (sum == .err) return .{ .scalar = sum };
    return .{ .scalar = value.divide(ctx.rules(), sum.number, 2) };
}

fn fnModeSngl(ctx: CallCtx, args: []const Value) FnError!Value {
    const nums = switch (try collectNumbers(ctx, args)) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    // The walk is over the UNSORTED collection — the tie between equal
    // counts goes to §5.6a's first encounter, so the sorted copy only
    // answers "how many". Strictly-greater keeps the first winner, and
    // a starting best of one is why a value seen once is not a mode.
    const sorted = try ctx.arena().dupe(f64, nums);
    std.mem.sort(f64, sorted, {}, std.sort.asc(f64));
    var best: ?f64 = null;
    var best_count: usize = 1;
    for (nums) |x| {
        const n = upperIdx(sorted, x) - lowerIdx(sorted, x);
        if (n > best_count) {
            best = x;
            best_count = n;
        }
    }
    return arith(best orelse return Value.err(.na));
}

const StatMoment = enum { var_p, var_s, stdev_p, stdev_s };

/// The four moment names are one computation — mean, then summed
/// squared deviations, two passes over the same collection the order
/// statistics sort. The divisor (`n` or `n − 1`) is the entire
/// `.P`/`.S` distinction, and the too-few-numbers error is spelled by
/// the division rather than tested for: one number under `.S` divides
/// by zero, which really is what a sample of one has no variance BY.
fn foldMoments(ctx: CallCtx, args: []const Value, mode: StatMoment) FnError!Value {
    const nums = switch (try collectNumbers(ctx, args)) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    // No numbers anywhere cannot reach the division (its mean is 0/0),
    // so the empty collection answers what the division would have.
    if (nums.len == 0) return Value.err(.div0);
    var total: f64 = 0;
    for (nums) |x| {
        const t = value.addSub(ctx.rules(), total, x, .add);
        if (t == .err) return .{ .scalar = t };
        total = t.number;
    }
    const n: f64 = @floatFromInt(nums.len);
    const mean = total / n;
    var ss: f64 = 0;
    for (nums) |x| {
        const d = x - mean;
        ss += d * d;
    }
    if (!std.math.isFinite(ss)) return Value.err(.num);
    const divisor: f64 = switch (mode) {
        .var_p, .stdev_p => n,
        .var_s, .stdev_s => n - 1,
    };
    const v = value.divide(ctx.rules(), ss, divisor);
    if (v == .err) return .{ .scalar = v };
    return switch (mode) {
        .var_p, .var_s => .{ .scalar = v },
        .stdev_p, .stdev_s => arith(@sqrt(v.number)),
    };
}

fn fnVarP(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldMoments(ctx, args, .var_p);
}

fn fnVarS(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldMoments(ctx, args, .var_s);
}

fn fnStdevP(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldMoments(ctx, args, .stdev_p);
}

fn fnStdevS(ctx: CallCtx, args: []const Value) FnError!Value {
    return foldMoments(ctx, args, .stdev_s);
}

/// §7's INC interpolation: rank `k·(n−1)`, split into knot and
/// fraction — exactly the sorted element when the rank lands on an
/// integer (the 0/0.25/0.5/0.75/1 knots over `n = 4m + 1` land there),
/// linear between the two neighbours when it does not.
fn percentileInc(s: []const f64, k: f64) Value {
    assert(s.len > 0);
    assert(k >= 0 and k <= 1);
    const pos = k * @as(f64, @floatFromInt(s.len - 1));
    const knot = @trunc(pos);
    const frac = pos - knot;
    const lo: usize = @intFromFloat(knot);
    if (frac == 0) return arith(s[lo]);
    return arith(s[lo] + frac * (s[lo + 1] - s[lo]));
}

fn fnPercentileInc(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = switch (try sortedNumbers(ctx, args[0..1])) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    if (scalarSlotError(args, 1)) |e| return .{ .scalar = e };
    const k = numArg(args, 1);
    if (s.len == 0 or k < 0 or k > 1) return Value.err(.num);
    return percentileInc(s, k);
}

fn fnQuartileInc(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = switch (try sortedNumbers(ctx, args[0..1])) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    if (scalarSlotError(args, 1)) |e| return .{ .scalar = e };
    // Truncation first, bounds second — CHOOSE/ADDRESS's house rule,
    // pinned pending the parked Excel leg.
    const q = @trunc(numArg(args, 1));
    if (s.len == 0 or q < 0 or q > 4) return Value.err(.num);
    return percentileInc(s, q / 4);
}

const Tail = enum { largest, smallest };

fn orderStat(ctx: CallCtx, args: []const Value, tail: Tail) FnError!Value {
    const s = switch (try sortedNumbers(ctx, args[0..1])) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    if (scalarSlotError(args, 1)) |e| return .{ .scalar = e };
    const k = @trunc(numArg(args, 1));
    if (s.len == 0 or k < 1 or k > @as(f64, @floatFromInt(s.len))) return Value.err(.num);
    const i: usize = @intFromFloat(k);
    return arith(switch (tail) {
        .largest => s[s.len - i],
        .smallest => s[i - 1],
    });
}

fn fnLarge(ctx: CallCtx, args: []const Value) FnError!Value {
    return orderStat(ctx, args, .largest);
}

fn fnSmall(ctx: CallCtx, args: []const Value) FnError!Value {
    return orderStat(ctx, args, .smallest);
}

fn fnRankEq(ctx: CallCtx, args: []const Value) FnError!Value {
    if (scalarSlotError(args, 0)) |e| return .{ .scalar = e };
    const x = numArg(args, 0);
    const s = switch (try sortedNumbers(ctx, args[1..2])) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    if (scalarSlotError(args, 2)) |e| return .{ .scalar = e };
    const lo = lowerIdx(s, x);
    const hi = upperIdx(s, x);
    // A number absent from the collection is `#N/A` — including absent
    // from the empty one.
    if (lo == hi) return Value.err(.na);
    // Ties share the TOP rank in both directions (`.EQ`'s letter):
    // descending counts the strictly larger, ascending the strictly
    // smaller. Zero or an omitted order is descending; any other
    // number — Excel reads it as a logical — is ascending.
    const order: f64 = if (args.len >= 3) numArg(args, 2) else 0;
    const rank: usize = if (order == 0) s.len - hi + 1 else lo + 1;
    return Value.num(@floatFromInt(rank));
}

// ─── lookups (§5.4b: equality AND ordering from `collation_v1`) ──

/// A rectangular view of one argument, with random access.
///
/// Aggregate walking (`visitArgs`) is a fold and needs no coordinates;
/// a lookup is a search along an axis and needs them, so a reference is
/// materialized here rather than streamed. The cell cap is §9's, which
/// is why a whole-column lookup is a **limit** rather than a hang —
/// making it fast is M7b2's row, not this one.
const Grid = struct {
    rows: u32,
    cols: u32,
    src: union(enum) { matrix: value.Matrix, scalar: value.ScalarValue },

    fn at(self: Grid, r: u32, c: u32) value.ScalarValue {
        return switch (self.src) {
            .scalar => |s| s,
            .matrix => |m| m.at(r, c),
        };
    }
};

/// `null` where the argument is not one rectangle — a multi-area union,
/// which every lookup in this batch answers `#VALUE!` for. A 3D span
/// never reaches here: §5.6g refuses one at an ineligible function
/// before evaluation starts.
fn gridOf(ctx: CallCtx, v: Value) FnError!?Grid {
    switch (v) {
        .scalar => |s| return Grid{ .rows = 1, .cols = 1, .src = .{ .scalar = s } },
        .missing_arg => return Grid{ .rows = 1, .cols = 1, .src = .{ .scalar = .blank } },
        .array => |m| return Grid{ .rows = m.rows, .cols = m.cols, .src = .{ .matrix = m } },
        .reference => |r| {
            const area = r.single() orelse return null;
            const shape = area.shape();
            var m = try ctx.ev.newMatrix(shape.rows, shape.cols);
            var it = try ctx.ev.readRange(area);
            while (try it.next()) |e| {
                m.set(
                    e.row.oneBased() - area.range.first.row.oneBased(),
                    e.col.zeroBased() - area.range.first.col.zeroBased(),
                    e.value,
                );
            }
            return Grid{ .rows = shape.rows, .cols = shape.cols, .src = .{ .matrix = m } };
        },
    }
}

/// One axis of a grid. `MATCH`, `XMATCH` and `XLOOKUP` search a vector;
/// `VLOOKUP` and `HLOOKUP` search the first column or row of a table.
const Vector = struct {
    grid: Grid,
    /// Down a column, rather than across a row.
    down: bool,
    len: u32,

    /// Always the FIRST column (or row) of the grid — a lookup table's
    /// key axis is its first, and a standalone vector has only one.
    fn at(self: Vector, i: u32) value.ScalarValue {
        return if (self.down) self.grid.at(i, 0) else self.grid.at(0, i);
    }
};

/// A grid that is a vector, whichever way it runs. `null` for a 2-D
/// one, which `MATCH` has no single axis to search.
fn vectorOf(g: Grid) ?Vector {
    if (g.cols == 1) return .{ .grid = g, .down = true, .len = g.rows };
    if (g.rows == 1) return .{ .grid = g, .down = false, .len = g.cols };
    return null;
}

/// Excel's match semantics, spelled once for the five names that share
/// them. `MATCH`'s type and `XMATCH`'s mode are two spellings of this.
const MatchMode = enum {
    /// Equality, with `*`/`?`/`~` inert.
    exact,
    /// Equality, with the wildcards active — what `MATCH(…,0)` and an
    /// unsorted `VLOOKUP` do, and what `XMATCH(…,2)` asks for by name.
    wildcard,
    /// The largest value ≤ the key (`MATCH` type 1, `XMATCH` mode −1).
    exact_or_smaller,
    /// The smallest value ≥ the key (`MATCH` type −1, `XMATCH` mode 1).
    exact_or_larger,
};

const SearchOrder = enum { first_to_last, last_to_first };

/// Lookup equality is `collation_v1`'s, reached through the criteria
/// matcher rather than through a second comparator: §5.4b names lookup
/// equality and criteria in the same sentence, the matcher is already
/// type-restricted the way a lookup is (a numeric key never matches a
/// text cell), and the wildcard engine is already there.
///
/// The lookup VALUE is not a criterion, though, which is why this is
/// not `criteria.parse`: that would read `VLOOKUP("<5",…)` as "less
/// than 5" where Excel looks for the literal text `<5`.
fn lookupCriterion(s: value.ScalarValue, wildcards: bool) criteria.Criterion {
    return switch (s) {
        .number => |n| .{ .relation = .eq, .operand = .{ .number = n } },
        .boolean => |b| .{ .relation = .eq, .operand = .{ .boolean = b } },
        .err => |e| .{ .relation = .eq, .operand = .{ .err = e } },
        .blank => .{ .relation = .eq, .operand = .empty },
        .text => |t| .{
            .relation = .eq,
            .operand = .{ .text = t },
            .is_pattern = wildcards and
                (criteria.hasWildcards(t) or std.mem.indexOfScalar(u8, t, '~') != null),
            .source = t,
        },
    };
}

/// Where the key is, along the vector — or `null` for no match.
fn scanVector(
    ctx: CallCtx,
    vec: Vector,
    key: value.ScalarValue,
    mode: MatchMode,
    order: SearchOrder,
) FnError!?u32 {
    const criterion = lookupCriterion(key, mode == .wildcard);
    // A blank key in an ordered scan compares as 0 — the same adoption
    // `Evaluator.compare` applies, hoisted here because the type
    // restriction below has to ask about the adopted type, not the
    // written one.
    const ordered_key = if (key == .blank) value.ScalarValue.fromNumber(0) else key;

    var best: ?u32 = null;
    var i: u32 = 0;
    while (i < vec.len) : (i += 1) {
        const idx = if (order == .last_to_first) vec.len - 1 - i else i;
        const cell = vec.at(idx);
        switch (mode) {
            .exact, .wildcard => {
                const hit = criteria.matches(criteriaContext(ctx), criterion, cell) catch |e|
                    return mapCriteriaError(e);
                if (hit) return idx;
            },
            .exact_or_smaller, .exact_or_larger => {
                // An empty cell is not a candidate, and an error in the
                // lookup vector is not one either: the pass is looking
                // for a value, and `#N/A` in a column is not an answer
                // to "where is 5". Neither propagates — the error the
                // caller sees is `#N/A`, from the failed match.
                if (cell == .blank or cell == .err) continue;
                if (ordered_key == .err) continue;
                // Excel's ordered match never crosses a type boundary,
                // so the total cross-type order (number < text <
                // logical) decides which cells are candidates and
                // nothing else.
                const cr = value.crossTypeRank(cell) orelse continue;
                const kr = value.crossTypeRank(ordered_key) orelse continue;
                if (cr != kr) continue;

                const rel = try ctx.ev.compare(cell, ordered_key);
                const eligible = switch (mode) {
                    .exact_or_smaller => rel != .gt,
                    .exact_or_larger => rel != .lt,
                    else => unreachable,
                };
                if (!eligible) continue;
                const b = best orelse {
                    best = idx;
                    continue;
                };
                const against = try ctx.ev.compare(cell, vec.at(b));
                const better = switch (mode) {
                    .exact_or_smaller => against == .gt,
                    .exact_or_larger => against == .lt,
                    else => unreachable,
                };
                // Ties go to the LAST position in array order, whichever
                // direction the scan ran — so `search_mode` changes an
                // exact match's answer and leaves an ordered one alone,
                // which is what makes the two search orders agree on
                // sorted data the way Excel's binary search does.
                if (better or (against == .eq and idx > b)) best = idx;
            },
        }
    }
    return best;
}

/// §5.3c's declaration order, taken by the implementation rather than
/// by the dispatcher — which is what `per_function_provenance` means
/// for these five names.
///
/// Two things `propagateAndInvoke` cannot do for a lookup. It cannot
/// see an error in the KEY slot, because that slot is `.value_any` and
/// a key usually arrives as a reference rather than as a scalar; and it
/// must NOT propagate an error found inside the lookup TABLE, because
/// that error is a value the lookup may or may not return. `tables` is
/// the bitmask of slots holding one, and every other slot is read in
/// declaration order through the same reduction the key needs.
fn lookupPropagate(ctx: CallCtx, args: []const Value, tables: u8) FnError!?value.ScalarValue {
    for (args, 0..) |a, k| {
        if (k < 8 and (tables >> @intCast(k)) & 1 == 1) continue;
        const s = try observedScalar(ctx, a);
        if (s == .err) return s;
    }
    return null;
}

const LookupAxis = enum { vertical, horizontal };

fn fnVLookup(ctx: CallCtx, args: []const Value) FnError!Value {
    return lookupTable(ctx, args, .vertical);
}

fn fnHLookup(ctx: CallCtx, args: []const Value) FnError!Value {
    return lookupTable(ctx, args, .horizontal);
}

/// `VLOOKUP` and `HLOOKUP` are one function under two axes — the table
/// is transposed and nothing else changes, which is why they share an
/// implementation rather than two that could drift.
fn lookupTable(ctx: CallCtx, args: []const Value, axis: LookupAxis) FnError!Value {
    // Slot 1 is the table; every other slot propagates, in order.
    if (try lookupPropagate(ctx, args, 0b0010)) |e| return .{ .scalar = e };
    const key = try observedScalar(ctx, args[0]);
    const table = (try gridOf(ctx, args[1])) orelse return Value.err(.value);

    // The result axis. Below 1 is a formula Excel calls `#VALUE!`;
    // beyond the table is `#REF!` — two different mistakes, and Excel
    // spells them differently.
    const wanted = std.math.trunc(numArg(args, 2));
    const limit: u32 = if (axis == .vertical) table.cols else table.rows;
    if (wanted < 1) return Value.err(.value);
    if (wanted > @as(f64, @floatFromInt(limit))) return Value.err(.ref);
    const offset: u32 = @as(u32, @intFromFloat(wanted)) - 1;

    // Excel's default is approximate, which is the default most people
    // did not want; it is still the default.
    const approximate = if (args.len >= 4) args[3].scalar.boolean else true;
    const keys: Vector = if (axis == .vertical)
        .{ .grid = table, .down = true, .len = table.rows }
    else
        .{ .grid = table, .down = false, .len = table.cols };

    const hit = (try scanVector(
        ctx,
        keys,
        key,
        if (approximate) .exact_or_smaller else .wildcard,
        .first_to_last,
    )) orelse return Value.err(.na);

    return .{
        .scalar = if (axis == .vertical) table.at(hit, offset) else table.at(offset, hit),
    };
}

fn fnMatch(ctx: CallCtx, args: []const Value) FnError!Value {
    if (try lookupPropagate(ctx, args, 0b0010)) |e| return .{ .scalar = e };
    const key = try observedScalar(ctx, args[0]);
    const g = (try gridOf(ctx, args[1])) orelse return Value.err(.value);
    // `MATCH` answers a position along one axis, and a 2-D array has no
    // single one to answer along.
    const vec = vectorOf(g) orelse return Value.err(.na);

    const t = std.math.trunc(if (args.len >= 3) numArg(args, 2) else 1);
    const mode: MatchMode = if (t > 0)
        .exact_or_smaller
    else if (t < 0)
        .exact_or_larger
    else
        .wildcard;

    const hit = (try scanVector(ctx, vec, key, mode, .first_to_last)) orelse
        return Value.err(.na);
    return Value.num(@floatFromInt(hit + 1));
}

/// `XMATCH`'s mode pair, shared with `XLOOKUP`. An unlisted mode is
/// `#VALUE!` rather than a nearest-neighbour reading of what the caller
/// might have meant.
const XModes = struct { mode: MatchMode, order: SearchOrder };

fn xModes(args: []const Value, mode_slot: usize, order_slot: usize) ?XModes {
    const m = std.math.trunc(if (args.len > mode_slot) numArg(args, mode_slot) else 0);
    const mode: MatchMode = if (m == 0)
        .exact
    else if (m == -1)
        .exact_or_smaller
    else if (m == 1)
        .exact_or_larger
    else if (m == 2)
        .wildcard
    else
        return null;

    // The two binary modes document a requirement on the *caller* (a
    // sorted array), not a different answer: over sorted input a linear
    // pass in the same direction lands on the same element, so they map
    // onto the two scan orders rather than onto a second algorithm.
    const s = std.math.trunc(if (args.len > order_slot) numArg(args, order_slot) else 1);
    const order: SearchOrder = if (s == 1 or s == 2)
        .first_to_last
    else if (s == -1 or s == -2)
        .last_to_first
    else
        return null;

    return .{ .mode = mode, .order = order };
}

fn fnXMatch(ctx: CallCtx, args: []const Value) FnError!Value {
    if (try lookupPropagate(ctx, args, 0b0010)) |e| return .{ .scalar = e };
    const key = try observedScalar(ctx, args[0]);
    const g = (try gridOf(ctx, args[1])) orelse return Value.err(.value);
    const vec = vectorOf(g) orelse return Value.err(.na);
    const m = xModes(args, 2, 3) orelse return Value.err(.value);

    const hit = (try scanVector(ctx, vec, key, m.mode, m.order)) orelse
        return Value.err(.na);
    return Value.num(@floatFromInt(hit + 1));
}

fn fnXLookup(ctx: CallCtx, args: []const Value) FnError!Value {
    // Slots 1 and 2 are the arrays — and slot 3, `if_not_found`, is
    // masked with them. It is not an array; it is a value this call
    // may RETURN, which puts it on the same side of the line for the
    // same reason: propagating it would make a successful lookup fail
    // over a fallback nobody reached. `XLOOKUP(20,…,A5)` is the hit,
    // and `XLOOKUP(99,…,A5)` is A5 — returned, not propagated.
    if (try lookupPropagate(ctx, args, 0b1110)) |e| return .{ .scalar = e };
    const key = try observedScalar(ctx, args[0]);
    const lg = (try gridOf(ctx, args[1])) orelse return Value.err(.value);
    const vec = vectorOf(lg) orelse return Value.err(.value);
    const rg = (try gridOf(ctx, args[2])) orelse return Value.err(.value);
    const m = xModes(args, 4, 5) orelse return Value.err(.value);

    // The return range is indexed along the axis the lookup vector runs
    // on, and must be the same length on it.
    const along: u32 = if (vec.down) rg.rows else rg.cols;
    if (along != vec.len) return Value.err(.value);

    const hit = (try scanVector(ctx, vec, key, m.mode, m.order)) orelse {
        // `if_not_found` replaces the `#N/A` a failed match would be,
        // and only that: it is not an `IFERROR`, so an error anywhere
        // else has already propagated (§5.3c) and never reaches here.
        if (args.len >= 4) return args[3];
        return Value.err(.na);
    };

    // A vector return range yields the element; a 2-D one yields the
    // whole row (or column) at the match, which is Excel's answer and
    // an array this evaluator already carries.
    const across: u32 = if (vec.down) rg.cols else rg.rows;
    if (across == 1) {
        return .{ .scalar = if (vec.down) rg.at(hit, 0) else rg.at(0, hit) };
    }
    var m2 = try value.Matrix.init(
        ctx.arena(),
        if (vec.down) 1 else across,
        if (vec.down) across else 1,
    );
    var k: u32 = 0;
    while (k < across) : (k += 1) {
        if (vec.down) m2.set(0, k, rg.at(hit, k)) else m2.set(k, 0, rg.at(k, hit));
    }
    return .{ .array = m2 };
}

fn fnIndex(ctx: CallCtx, args: []const Value) FnError!Value {
    const g = (try gridOf(ctx, args[0])) orelse return Value.err(.value);
    const first = std.math.trunc(numArg(args, 1));

    var want_row = first;
    var want_col: f64 = if (args.len >= 3) std.math.trunc(numArg(args, 2)) else 0;
    if (args.len < 3) {
        // One index runs along a vector's own axis; on a 2-D array it
        // selects a whole row, which is what a bare `0` column means
        // below.
        if (g.rows == 1) {
            want_row = 1;
            want_col = first;
        } else if (g.cols == 1) {
            want_col = 1;
        }
    }

    if (want_row < 0 or want_col < 0) return Value.err(.value);
    if (want_row > @as(f64, @floatFromInt(g.rows))) return Value.err(.ref);
    if (want_col > @as(f64, @floatFromInt(g.cols))) return Value.err(.ref);
    const r: u32 = @intFromFloat(want_row);
    const c: u32 = @intFromFloat(want_col);

    if (r > 0 and c > 0) return .{ .scalar = g.at(r - 1, c - 1) };
    // A zero index means "the whole axis" — the form that makes
    // `INDEX(A1:B3,0,2)` a column rather than an error.
    const rows: u32 = if (r == 0) g.rows else 1;
    const cols: u32 = if (c == 0) g.cols else 1;
    if (rows == 1 and cols == 1) {
        return .{ .scalar = g.at(if (r == 0) 0 else r - 1, if (c == 0) 0 else c - 1) };
    }
    var m = try value.Matrix.init(ctx.arena(), rows, cols);
    var i: u32 = 0;
    while (i < rows) : (i += 1) {
        var j: u32 = 0;
        while (j < cols) : (j += 1) {
            m.set(i, j, g.at(if (r == 0) i else r - 1, if (c == 0) j else c - 1));
        }
    }
    return .{ .array = m };
}

// ── position: what a reference IS ──

/// The first area of a reference argument. The `.reference` coercion
/// class has already turned a non-reference into `#VALUE!` and
/// `.propagate` has already returned it, so the `else` arm is
/// unreachable in practice and stated anyway — an exhaustive switch is
/// cheaper than a comment claiming it cannot happen.
fn firstArea(v: Value) ?env.RangeRef {
    return switch (v) {
        .reference => |r| if (r.areas.len == 0) null else r.areas[0],
        else => null,
    };
}

fn fnRow(ctx: CallCtx, args: []const Value) FnError!Value {
    if (args.len == 0) {
        const s = ctx.site() orelse return error.AnchorRequired;
        return Value.num(@floatFromInt(s.row.oneBased()));
    }
    const area = firstArea(args[0]) orelse return Value.err(.value);
    return Value.num(@floatFromInt(area.range.first.row.oneBased()));
}

fn fnColumn(ctx: CallCtx, args: []const Value) FnError!Value {
    if (args.len == 0) {
        const s = ctx.site() orelse return error.AnchorRequired;
        return Value.num(@floatFromInt(s.col.zeroBased() + 1));
    }
    const area = firstArea(args[0]) orelse return Value.err(.value);
    return Value.num(@floatFromInt(area.range.first.col.zeroBased() + 1));
}

const Axis = enum { rows, cols };

/// How far an argument reaches along one axis. No cell is read: the
/// answer is a property of the shape, which is why `ROWS(A1:A9)` is 9
/// whether or not anything is stored in it.
fn spanOf(v: Value, axis: Axis) u32 {
    return switch (v) {
        .reference => |r| blk: {
            if (r.areas.len == 0) break :blk 1;
            const s = r.areas[0].shape();
            break :blk if (axis == .rows) s.rows else s.cols;
        },
        .array => |m| if (axis == .rows) m.rows else m.cols,
        .scalar, .missing_arg => 1,
    };
}

fn fnRows(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return Value.num(@floatFromInt(spanOf(args[0], .rows)));
}

fn fnColumns(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return Value.num(@floatFromInt(spanOf(args[0], .cols)));
}

// ── M7b2: ADDRESS — the spelling of a reference, from numbers ──

/// Whether a sheet name can stand unquoted in a reference. Pinned
/// conservatively: bare iff ASCII, letter-or-underscore first,
/// alphanumeric-or-underscore throughout. Everything else — spaces,
/// leading digits, Unicode, punctuation — is quoted, which every
/// consumer of the quoted form accepts, so quoting too much is safe in
/// a way the reverse is not. The empty name is bare: `ADDRESS` with
/// `sheet_text = ""` answers `!$A$1`, Excel's own spelling for it.
fn sheetNeedsQuotes(name: []const u8) bool {
    if (name.len == 0) return false;
    if (!std.ascii.isAlphabetic(name[0]) and name[0] != '_') return true;
    for (name) |c| {
        if (!std.ascii.isAlphanumeric(c) and c != '_') return true;
    }
    return false;
}

fn appendInt(out: *std.ArrayListUnmanaged(u8), a: std.mem.Allocator, n: u32) FnError!void {
    var buf: [10]u8 = undefined;
    const len = std.fmt.printInt(&buf, n, 10, .lower, .{});
    try out.appendSlice(a, buf[0..len]);
}

/// The boolean a `.logical` slot was coerced to — `textArg`'s mirror.
fn boolArg(args: []const Value, i: usize) bool {
    const s = args[i].scalar;
    assert(s == .boolean);
    return s.boolean;
}

/// `ADDRESS(row, column, [abs], [a1], [sheet])`. Text out — never a
/// reference: that door is `INDIRECT`'s, and the M5a2 pair stays two.
///
/// `abs` reads 1 = both halves anchored, 2 = row, 3 = column, 4 =
/// neither; anything else is `#VALUE!`. `a1 = FALSE` spells R1C1 — an
/// anchored half as `R2`/`C3`, a relative one bracketed as `R[2]`/
/// `C[3]`, Excel's documented output — and producing that text is not
/// consuming it: v1 still refuses to *read* R1C1 (`INDIRECT`'s
/// construct refusal), which `INDIRECT(ADDRESS(…))` fixtures pin from
/// both sides. Both coordinates truncate toward zero and must land
/// inside the grid; the spelling of a cell that cannot exist is
/// `#VALUE!`.
fn fnAddress(ctx: CallCtx, args: []const Value) FnError!Value {
    const row_f = @trunc(numArg(args, 0));
    const col_f = @trunc(numArg(args, 1));
    if (row_f < 1 or row_f > @as(f64, @floatFromInt(coords.max_row))) return Value.err(.value);
    if (col_f < 1 or col_f > @as(f64, @floatFromInt(coords.max_col_1based))) return Value.err(.value);
    const row_1: u32 = @intFromFloat(row_f);
    const col_1: u32 = @intFromFloat(col_f);

    // An ELIDED argument is not an omitted one (`optNum`'s rule): the
    // slot became blank and then coerced — 0 for `abs`, which is not a
    // mode, and FALSE for `a1`. Only a slot that is absent from the
    // call takes the documented default.
    const abs_f: f64 = if (args.len > 2) @trunc(numArg(args, 2)) else 1;
    if (abs_f < 1 or abs_f > 4) return Value.err(.value);
    const abs: u3 = @intFromFloat(abs_f);
    const anchor_row = abs == 1 or abs == 2;
    const anchor_col = abs == 1 or abs == 3;

    const a1_style = if (args.len > 3) boolArg(args, 3) else true;

    const a = ctx.arena();
    var out: std.ArrayListUnmanaged(u8) = .empty;
    if (args.len > 4) {
        const sheet = textArg(args, 4);
        if (sheetNeedsQuotes(sheet)) {
            try out.append(a, '\'');
            for (sheet) |c| {
                if (c == '\'') try out.append(a, '\'');
                try out.append(a, c);
            }
            try out.append(a, '\'');
        } else {
            try out.appendSlice(a, sheet);
        }
        try out.append(a, '!');
    }

    if (a1_style) {
        var buf: [coords.format_buf_len]u8 = undefined;
        const cell = coords.Cell{
            // In-grid by the checks above, so neither conversion can
            // fail.
            .col = coords.Col.fromOneBased(col_1) catch unreachable,
            .row = coords.Row.fromOneBased(row_1) catch unreachable,
            .anchor = .{ .col = anchor_col, .row = anchor_row },
        };
        try out.appendSlice(a, coords.formatCell(&buf, cell));
    } else {
        try out.append(a, 'R');
        if (!anchor_row) try out.append(a, '[');
        try appendInt(&out, a, row_1);
        if (!anchor_row) try out.append(a, ']');
        try out.append(a, 'C');
        if (!anchor_col) try out.append(a, '[');
        try appendInt(&out, a, col_1);
        if (!anchor_col) try out.append(a, ']');
    }
    return .{ .scalar = .{ .text = out.items } };
}

// ── M5a2: the two reference-producing rows ──

/// `INDIRECT(ref_text, [a1])`.
///
/// The second argument is not a formatting preference: `a1 = FALSE`
/// requests an R1C1 reference, which v1 refuses everywhere else (the
/// tokenizer has a refusal reason for exactly it). So it refuses here
/// too, as a **construct** rather than as `#REF!` — the text was not
/// malformed, it was R1C1, and answering `#REF!` would claim otherwise.
fn fnIndirect(ctx: CallCtx, args: []const Value) FnError!Value {
    if (args.len > 1) {
        const a1 = args[1].scalar;
        // `.logical` already refused text and already propagated an
        // error; a missing second argument arrives as `blank`, which is
        // FALSE by coercion — but an OMITTED one is Excel's TRUE. The
        // dispatcher hands `missing_arg` through untouched, which is why
        // this asks the `Value` and not just the scalar.
        const omitted = args[1] == .missing_arg;
        if (!omitted and a1 == .boolean and !a1.boolean) return error.UnsupportedConstruct;
    }
    const spelling = switch (args[0]) {
        .scalar => |s| switch (s) {
            .text => |t| t,
            // A blank or a number is not a reference spelling. Excel
            // answers `#REF!`, which is a value: the formula is
            // well-formed and denotes nothing.
            else => return Value.err(.ref),
        },
        else => return Value.err(.ref),
    };
    return ctx.ev.referenceFromText(spelling);
}

/// `OFFSET(reference, rows, cols, [height], [width])`.
///
/// Excel truncates the four numeric arguments toward zero rather than
/// rounding them, so `OFFSET(A1,1.9,0)` is `A2` and not `A3`.
fn fnOffset(ctx: CallCtx, args: []const Value) FnError!Value {
    const base = firstArea(args[0]) orelse return Value.err(.value);
    // A multi-area reference has no single origin to displace, and
    // picking one would be a guess about which. `#VALUE!` is Excel's
    // answer and it is also the honest one.
    if (args[0].reference.areas.len != 1) return Value.err(.value);

    const row_delta = truncArg(args[1]) orelse return Value.err(.value);
    const col_delta = truncArg(args[2]) orelse return Value.err(.value);
    const shape = base.shape();
    const height = if (args.len > 3 and args[3] != .missing_arg)
        truncArg(args[3]) orelse return Value.err(.value)
    else
        @as(i64, shape.rows);
    const width = if (args.len > 4 and args[4] != .missing_arg)
        truncArg(args[4]) orelse return Value.err(.value)
    else
        @as(i64, shape.cols);

    return ctx.ev.offsetReference(base, row_delta, col_delta, height, width);
}

/// One numeric argument, truncated toward zero. Null when it is so large
/// that no coordinate arithmetic could survive it — the caller turns
/// that into a value, never into a wrapped integer.
fn truncArg(v: Value) ?i64 {
    const n = switch (v) {
        .scalar => |s| switch (s) {
            .number => |x| x,
            // A blank slot is zero, which is what an explicitly empty
            // `OFFSET(A1,,1)` means.
            .blank => 0,
            else => return null,
        },
        .missing_arg => 0,
        else => return null,
    };
    const t = @trunc(n);
    const bound = @as(f64, @floatFromInt(env.max_addressable_offset));
    if (t > bound or t < -bound) return null;
    return @intFromFloat(t);
}

// ─── the frozen inventory (committed data) ───────────────────────

/// The authoritative v1 function list. Data, not code: every F-batch PR
/// regenerates its count from this file (§7).
pub const inventory_v1 = @embedFile("function_inventory_v1.tsv");

/// Frozen at M3a2. Asserted against the file, so the two cannot drift.
pub const inventory_count: usize = 183;

pub const InventoryEntry = struct {
    name: []const u8,
    milestone: []const u8,
    /// `-` where the ladder row names no F-batch label.
    batch: []const u8,
};

pub const InventoryIterator = struct {
    rest: []const u8,

    pub fn next(self: *InventoryIterator) ?InventoryEntry {
        while (self.rest.len > 0) {
            const end = std.mem.indexOfScalar(u8, self.rest, '\n') orelse self.rest.len;
            const line = self.rest[0..end];
            self.rest = self.rest[@min(end + 1, self.rest.len)..];
            if (line.len == 0 or line[0] == '#') continue;
            var parts = std.mem.splitScalar(u8, line, '\t');
            const name = parts.next() orelse continue;
            const milestone = parts.next() orelse continue;
            const batch = parts.next() orelse continue;
            return .{ .name = name, .milestone = milestone, .batch = batch };
        }
        return null;
    }
};

pub fn inventory() InventoryIterator {
    return .{ .rest = inventory_v1 };
}

pub fn inInventory(name: []const u8) bool {
    var it = inventory();
    while (it.next()) |e| {
        if (std.mem.eql(u8, e.name, name)) return true;
    }
    return false;
}

// ─── M4f / F1c-text: the implementations ─────────────────────────

/// §9's cell-text cap, in **code points** — not index units, so the two
/// compatibility versions agree about where it is.
///
/// Producing longer text is an Excel-DOMAIN rule, not a refusal: Excel's
/// own `REPT` answers `#VALUE!` past this length, which is a successful
/// error value a formula can catch with `IFERROR`. A typed refusal here
/// would turn a workbook Excel opens into one zlsx will not evaluate.
const max_cell_text_code_points: usize = 32_767;

/// The one way produced text leaves this batch. Slicing functions do not
/// come through it — a slice cannot be longer than what it was cut from
/// — but everything that GROWS a string does, including the `&` operator,
/// which reaches this through `cappedText`.
fn producedText(s: []const u8) Value {
    return .{ .scalar = cappedText(s) };
}

/// The cap as a scalar, for the evaluator's `&`. Public because the
/// operator is the evaluator's and the rule is this batch's, and the
/// alternative is two places that both know what 32 767 means.
pub fn cappedText(s: []const u8) value.ScalarValue {
    if (codePointCount(s) > max_cell_text_code_points) {
        return value.ScalarValue.errorOf(.value);
    }
    return .{ .text = s };
}

fn codePointCount(s: []const u8) usize {
    // Invalid UTF-8 counts by bytes, the same total answer `text.zig`
    // and `criteria.fold` give it.
    return std.unicode.utf8CountCodepoints(s) catch s.len;
}

/// The text a `.text` slot was coerced to. The mirror of `numArg`: the
/// dispatcher already ran §5.3b's text column, so an implementation that
/// re-derived it would be deciding `TRUE` prints as `"TRUE"` twice.
fn textArg(args: []const Value, i: usize) []const u8 {
    const s = args[i].scalar;
    assert(s == .text);
    return s.text;
}

/// A count or position argument. Excel truncates a fractional one toward
/// zero — `LEFT("abcd",2.9)` is `"ab"` — and answers `#VALUE!` for a
/// negative one. Null means that `#VALUE!`.
fn countOf(x: f64) ?usize {
    if (x < 0) return null;
    const t = @trunc(x);
    // Any count past the largest string is the whole string, and every
    // caller clamps, so saturating here costs nothing and keeps the
    // conversion total.
    if (t >= @as(f64, @floatFromInt(std.math.maxInt(u32)))) return std.math.maxInt(u32);
    return @intFromFloat(t);
}

/// An optional trailing numeric argument. `LEFT(a,)` is not `LEFT(a)`:
/// the omitted argument became blank and then 0, and Excel agrees.
fn optNum(args: []const Value, i: usize, absent: f64) f64 {
    if (args.len <= i) return absent;
    return numArg(args, i);
}

/// Cut `count` units from `start`, converting §5.4d's one
/// unrepresentable case into the typed refusal it is.
fn sliceUnits(ctx: CallCtx, s: []const u8, start: usize, count: usize) FnError!Value {
    const out = text.sliceUnits(ctx.cv(), s, start, count) catch |e| switch (e) {
        error.SplitSurrogate => return error.ResultNotRepresentable,
    };
    return .{ .scalar = .{ .text = out } };
}

fn fnLen(ctx: CallCtx, args: []const Value) FnError!Value {
    return Value.num(@floatFromInt(text.unitLen(ctx.cv(), textArg(args, 0))));
}

fn fnLeft(ctx: CallCtx, args: []const Value) FnError!Value {
    const n = countOf(optNum(args, 1, 1)) orelse return Value.err(.value);
    return sliceUnits(ctx, textArg(args, 0), 0, n);
}

fn fnRight(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = textArg(args, 0);
    const n = countOf(optNum(args, 1, 1)) orelse return Value.err(.value);
    const total = text.unitLen(ctx.cv(), s);
    // Asking for more than there is yields all of it rather than
    // underflowing the start position.
    const start = if (n >= total) 0 else total - n;
    return sliceUnits(ctx, s, start, n);
}

fn fnMid(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = textArg(args, 0);
    // The 1-based start is checked BEFORE truncation, which is what
    // makes `MID(s,0.5,1)` `#VALUE!` and `MID(s,1.5,1)` the first
    // character.
    const start_1 = numArg(args, 1);
    if (start_1 < 1) return Value.err(.value);
    const n = countOf(numArg(args, 2)) orelse return Value.err(.value);
    const start = (countOf(start_1) orelse unreachable) - 1;
    return sliceUnits(ctx, s, start, n);
}

fn fnReplace(ctx: CallCtx, args: []const Value) FnError!Value {
    const old = textArg(args, 0);
    const start_1 = numArg(args, 1);
    if (start_1 < 1) return Value.err(.value);
    const count = countOf(numArg(args, 2)) orelse return Value.err(.value);
    const new = textArg(args, 3);
    const start = (countOf(start_1) orelse unreachable) - 1;

    const head_end = text.byteOfUnit(ctx.cv(), old, start) catch
        return error.ResultNotRepresentable;
    const tail_start = text.byteOfUnit(ctx.cv(), old, start +| count) catch
        return error.ResultNotRepresentable;

    const out = try std.mem.concat(ctx.arena(), u8, &.{
        old[0..head_end],
        new,
        old[tail_start..],
    });
    return producedText(out);
}

fn fnFind(ctx: CallCtx, args: []const Value) FnError!Value {
    const needle = textArg(args, 0);
    const hay = textArg(args, 1);
    const start_1 = optNum(args, 2, 1);
    if (start_1 < 1) return Value.err(.value);
    const start = (countOf(start_1) orelse unreachable) - 1;
    if (start > text.unitLen(ctx.cv(), hay)) return Value.err(.value);

    const from = text.byteOfUnit(ctx.cv(), hay, start) catch
        return error.ResultNotRepresentable;
    // A raw byte search, and it is exact rather than approximate: UTF-8
    // is self-synchronizing, so a valid needle can only ever match on a
    // character boundary of a valid haystack.
    const at = std.mem.indexOfPos(u8, hay, from, needle) orelse
        return Value.err(.value);
    return Value.num(@floatFromInt(text.unitOfByte(ctx.cv(), hay, at) + 1));
}

fn fnSearch(ctx: CallCtx, args: []const Value) FnError!Value {
    const needle = textArg(args, 0);
    const hay = textArg(args, 1);
    const start_1 = optNum(args, 2, 1);
    if (start_1 < 1) return Value.err(.value);
    const start = (countOf(start_1) orelse unreachable) - 1;
    if (start > text.unitLen(ctx.cv(), hay)) return Value.err(.value);

    // Units in, code points through the matcher, units out: the fold's
    // positional map is keyed by code point and cannot be keyed by
    // anything else, since a compatibility version is not a property of
    // a string.
    const from_cp = text.codePointOfUnit(ctx.cv(), hay, start);
    const cx: criteria.Context = .{
        .allocator = ctx.arena(),
        .collation = ctx.collation(),
        .fidelity = ctx.fidelity(),
    };
    const hit = criteria.searchText(cx, needle, hay, from_cp) catch |e| switch (e) {
        error.OutOfMemory => return error.OutOfMemory,
        else => return Value.err(.value),
    };
    const cp = hit orelse return Value.err(.value);
    return Value.num(@floatFromInt(text.unitOfCodePoint(ctx.cv(), hay, cp) + 1));
}

fn fnUpper(ctx: CallCtx, args: []const Value) FnError!Value {
    return producedText(try casing.toUpper(ctx.arena(), textArg(args, 0)));
}

fn fnLower(ctx: CallCtx, args: []const Value) FnError!Value {
    return producedText(try casing.toLower(ctx.arena(), textArg(args, 0)));
}

/// `PROPER(text)` — M8b. The whole derivation — which scalars begin
/// words AND what title-casing does to them — is `casing.toProper`'s,
/// so a second caller can never disagree with this one about either
/// half.
fn fnProper(ctx: CallCtx, args: []const Value) FnError!Value {
    return producedText(try casing.toProper(ctx.arena(), textArg(args, 0)));
}

fn fnTrim(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = textArg(args, 0);
    var out: std.ArrayListUnmanaged(u8) = .empty;
    try out.ensureTotalCapacity(ctx.arena(), s.len);

    // Excel's `TRIM` is about the SPACE character (0x20) and nothing
    // else: a tab, a newline and a non-breaking space all survive it,
    // which is why `CLEAN` exists separately (M8c). Bytes are enough —
    // 0x20 cannot occur inside a multi-byte UTF-8 sequence.
    var i: usize = 0;
    var pending_gap = false;
    var wrote_any = false;
    while (i < s.len) : (i += 1) {
        if (s[i] == ' ') {
            pending_gap = wrote_any;
            continue;
        }
        if (pending_gap) {
            try out.append(ctx.arena(), ' ');
            pending_gap = false;
        }
        try out.append(ctx.arena(), s[i]);
        wrote_any = true;
    }
    return .{ .scalar = .{ .text = try out.toOwnedSlice(ctx.arena()) } };
}

fn fnExact(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    // Byte equality, deliberately not `collation_v1`: `EXACT` is the one
    // text comparison in the language that distinguishes case, and it
    // does not normalize either — `"café"` precomposed and decomposed
    // are different strings here, as they are everywhere else in §5.4b.
    return Value.boolean(std.mem.eql(u8, textArg(args, 0), textArg(args, 1)));
}

fn fnSubstitute(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = textArg(args, 0);
    const old = textArg(args, 1);
    const new = textArg(args, 2);
    // Which occurrence, if the caller named one. Excel counts from 1 and
    // answers `#VALUE!` for 0 or less.
    const which: ?usize = if (args.len >= 4) blk: {
        const n = numArg(args, 3);
        if (n < 1) return Value.err(.value);
        break :blk countOf(n) orelse unreachable;
    } else null;

    // Replacing the empty string would match everywhere and terminate
    // nowhere; Excel returns the text untouched.
    if (old.len == 0) return .{ .scalar = .{ .text = s } };

    var out: std.ArrayListUnmanaged(u8) = .empty;
    try out.ensureTotalCapacity(ctx.arena(), s.len);
    var i: usize = 0;
    var seen: usize = 0;
    while (std.mem.indexOfPos(u8, s, i, old)) |at| {
        seen += 1;
        try out.appendSlice(ctx.arena(), s[i..at]);
        if (which == null or which.? == seen) {
            try out.appendSlice(ctx.arena(), new);
        } else {
            try out.appendSlice(ctx.arena(), old);
        }
        i = at + old.len;
    }
    try out.appendSlice(ctx.arena(), s[i..]);
    return producedText(try out.toOwnedSlice(ctx.arena()));
}

fn fnRept(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = textArg(args, 0);
    const n = countOf(numArg(args, 1)) orelse return Value.err(.value);
    if (n == 0 or s.len == 0) return .{ .scalar = .{ .text = "" } };

    // The length check happens BEFORE the allocation, not after it:
    // `REPT("x",1e9)` is `#VALUE!` in Excel, and reaching that answer by
    // way of a gigabyte would be a §9 limit pretending to be a formula
    // result.
    const per = codePointCount(s);
    if (per * n > max_cell_text_code_points) return Value.err(.value);

    const out = try ctx.arena().alloc(u8, s.len * n);
    var i: usize = 0;
    while (i < n) : (i += 1) @memcpy(out[i * s.len ..][0..s.len], s);
    return .{ .scalar = .{ .text = out } };
}

fn fnValue(ctx: CallCtx, args: []const Value) FnError!Value {
    // §5.4b names `VALUE` a locale-sensitive PARSE, and §5.3b already
    // splits text three ways for exactly this: a number, a `#VALUE!`,
    // and text that parses only under some locale. The third is a typed
    // refusal rather than a guess — `VALUE("1,5")` is 1.5 in Germany and
    // 15 in the United States, and zlsx has no locale to pick with.
    return switch (value.coerceToNumber(args[0].scalar, ctx.fidelity(), .text_coercion)) {
        .number => |n| arith(n),
        .value => |v| .{ .scalar = v },
        .locale_refusal => error.LocaleSensitiveInput,
    };
}

fn fnChar(ctx: CallCtx, args: []const Value) FnError!Value {
    const n = numArg(args, 0);
    const code = countOf(n) orelse return Value.err(.value);
    // Excel's range is 1..255. Zero is `#VALUE!` rather than NUL: a
    // string cannot hold it in a workbook either.
    if (code < 1 or code > 255) return Value.err(.value);
    const cp = codePageDecode(ctx.platformProfile(), @intCast(code));
    var buf: [4]u8 = undefined;
    const len = std.unicode.utf8Encode(cp, &buf) catch unreachable;
    const out = try ctx.arena().dupe(u8, buf[0..len]);
    return .{ .scalar = .{ .text = out } };
}

fn fnCode(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = textArg(args, 0);
    if (s.len == 0) return Value.err(.value);
    const seq_len = std.unicode.utf8ByteSequenceLength(s[0]) catch 1;
    const cp: u21 = if (seq_len <= s.len)
        std.unicode.utf8Decode(s[0..seq_len]) catch s[0]
    else
        s[0];
    return Value.num(@floatFromInt(codePageEncode(ctx.platformProfile(), cp)));
}

// ── the code page (§5.4b) ──

/// Windows-1252's five positions that are not Latin-1 and not defined
/// either way in the code page: 0x81, 0x8D, 0x8F, 0x90, 0x9D. They map
/// to the matching C1 control, which is what Windows itself does with
/// them.
const cp1252_high = [32]u21{
    0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021,
    0x02C6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008D, 0x017D, 0x008F,
    0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014,
    0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x009D, 0x017E, 0x0178,
};

fn codePageDecode(profile: run_inputs.PlatformProfile, code: u8) u21 {
    return switch (profile) {
        .windows_1252 => if (code >= 0x80 and code <= 0x9F)
            cp1252_high[code - 0x80]
        else
            code,
    };
}

/// The inverse, with Excel's substitution for anything the code page
/// cannot name: 63, the code of `?`. `CODE` reports a position in a
/// 256-entry table, so a character outside it has no number to report —
/// `UNICODE` (M8c) is the function that answers the other question.
fn codePageEncode(profile: run_inputs.PlatformProfile, cp: u21) u8 {
    switch (profile) {
        .windows_1252 => {
            if (cp < 0x80 or (cp >= 0xA0 and cp <= 0xFF)) return @intCast(cp);
            for (cp1252_high, 0..) |mapped, i| {
                if (mapped == cp) return @intCast(0x80 + i);
            }
            return '?';
        },
    }
}

// ── joining ──

/// `CONCAT` and `TEXTJOIN` share one accumulator because they differ in
/// exactly two ways — a delimiter and whether empties count — and a
/// second walk would be a second answer to "what does a range
/// contribute".
const JoinAcc = struct {
    ctx: CallCtx,
    out: std.ArrayListUnmanaged(u8) = .empty,
    delimiter: []const u8 = "",
    skip_empty: bool = false,
    wrote_any: bool = false,
    failed: ?value.ScalarValue = null,
    overflowed: bool = false,

    /// The largest a within-cap result can possibly be: 32 767 code
    /// points at four bytes each. Past it the answer is `#VALUE!`
    /// whatever comes next, which is what lets a dense walk over a whole
    /// column stop rather than emit a million delimiters.
    const byte_ceiling = max_cell_text_code_points * 4;

    fn visit(self: *JoinAcc, s: value.ScalarValue, via_range: bool) FnError!bool {
        _ = via_range;
        if (s == .err) {
            // An error anywhere in the arguments — including inside a
            // range — is the answer. Joining around it would hide it.
            self.failed = s;
            return false;
        }
        const t = try self.ctx.ev.toText(s);
        if (self.skip_empty and t.len == 0) return true;
        if (self.wrote_any and self.delimiter.len > 0) {
            try self.out.appendSlice(self.ctx.arena(), self.delimiter);
        }
        try self.out.appendSlice(self.ctx.arena(), t);
        self.wrote_any = true;
        if (self.out.items.len > byte_ceiling) {
            self.overflowed = true;
            return false;
        }
        return true;
    }

    fn finish(self: *JoinAcc) FnError!Value {
        if (self.failed) |f| return .{ .scalar = f };
        if (self.overflowed) return Value.err(.value);
        return producedText(try self.out.toOwnedSlice(self.ctx.arena()));
    }
};

fn fnConcat(ctx: CallCtx, args: []const Value) FnError!Value {
    // Sparse: `CONCAT` contributes nothing for a blank, so the blanks a
    // sparse walk never yields would have contributed nothing anyway.
    var acc: JoinAcc = .{ .ctx = ctx };
    try visitArgs(ctx, args, &acc);
    return acc.finish();
}

/// Walk arguments the way `visitArgs` does, except that a reference is
/// walked **densely** — every coordinate in the area, blanks included.
///
/// §5.6a's sparse iteration is right for every aggregate M4e shipped,
/// because none of them can tell a blank from an absence. `TEXTJOIN`
/// with `ignore_empty` false is the first function in the ladder that
/// can: each blank is an empty field, so skipping one silently drops a
/// delimiter and shifts everything after it. The walk is bounded not by
/// the area but by the accumulator, which stops as soon as the result
/// cannot come in under §9's cap.
fn visitArgsDense(ctx: CallCtx, args: []const Value, acc: *JoinAcc) FnError!void {
    for (args) |a| switch (a) {
        .missing_arg => {
            if (!try acc.visit(.blank, false)) return;
        },
        .scalar => |s| {
            if (!try acc.visit(s, false)) return;
        },
        .array => |m| for (m.cells) |s| {
            if (!try acc.visit(s, true)) return;
        },
        .reference => |r| for (r.areas) |area| {
            var it = try ctx.ev.readRange(area);
            var expected: u64 = 0;
            while (try it.next()) |e| {
                // The sparse iterator yields stored cells in row-major
                // order, so the gap between where it is and where it
                // should be is exactly the run of blanks to emit.
                const at = area.offsetOf(e.row, e.col) orelse continue;
                while (expected < at) : (expected += 1) {
                    if (!try acc.visit(.blank, true)) return;
                }
                if (!try acc.visit(e.value, true)) return;
                expected = at + 1;
            }
            while (expected < area.cellCount()) : (expected += 1) {
                if (!try acc.visit(.blank, true)) return;
            }
        },
    };
}

fn fnConcatenate(ctx: CallCtx, args: []const Value) FnError!Value {
    // Every slot is `.text`, so the arguments arrived already coerced
    // and a range in one of them was intersected or lifted on the way —
    // which is the documented difference from `CONCAT`, and the reason
    // this one does not walk ranges.
    var out: std.ArrayListUnmanaged(u8) = .empty;
    for (args, 0..) |_, i| try out.appendSlice(ctx.arena(), textArg(args, i));
    return producedText(try out.toOwnedSlice(ctx.arena()));
}

fn fnTextJoin(ctx: CallCtx, args: []const Value) FnError!Value {
    const skip_empty = args[1].scalar.boolean;
    var acc: JoinAcc = .{
        .ctx = ctx,
        .delimiter = textArg(args, 0),
        .skip_empty = skip_empty,
    };
    // The flag decides which walk, because it decides whether a blank is
    // observable: skipping empties makes a blank and an absence the same
    // thing again, and a sparse walk is then both correct and cheaper.
    if (skip_empty) {
        try visitArgs(ctx, args[2..], &acc);
    } else {
        try visitArgsDense(ctx, args[2..], &acc);
    }
    return acc.finish();
}

// ─── M4g / F1c-date: the implementations ─────────────────────────

/// A serial argument, split into its day and its time.
///
/// Every date-reading function starts here, so the domain check happens
/// once: a negative serial is `#NUM!` — Excel's answer for a date before
/// its epoch — and so is one past 9999-12-31. Truncation is Excel's too:
/// `YEAR(43831.9)` reads the day 43831 sits in.
fn serialParts(x: f64) ?struct { days: i32, fraction: f64 } {
    const parts = serial_date.splitSerial(x) catch return null;
    return .{ .days = parts.days, .fraction = parts.fraction };
}

fn dateOf(ctx: CallCtx, x: f64) ?serial_date.Date {
    const parts = serialParts(x) orelse return null;
    return serial_date.dateFromSerial(ctx.dateSystem(), parts.days) catch null;
}

fn fnDate(ctx: CallCtx, args: []const Value) FnError!Value {
    const y_raw = @trunc(numArg(args, 0));
    const m_raw = @trunc(numArg(args, 1));
    const d_raw = @trunc(numArg(args, 2));

    // Excel's two-digit-year window, on the ARGUMENT rather than on
    // text: `DATE(20,1,1)` is 1920, not 2020, because the rule for a
    // numeric year is "0–1899 means 1900 + y" and not the text
    // grammar's 00–29/30–99 split. Two rules, deliberately different,
    // and this is the one the function argument takes.
    var year = y_raw;
    if (year < 0 or year > 9999) return Value.err(.num);
    if (year < 1900) year += 1900;

    // Month and day overflow into the calendar instead of failing:
    // `DATE(2020,13,1)` is January 2021 and `DATE(2020,1,32)` is
    // February 1st. Excel documents both, and they are what makes
    // `DATE(YEAR(d),MONTH(d)+1,1)` the idiomatic next-month formula.
    const total_months = year * 12 + (m_raw - 1);
    if (@abs(total_months) > 1_000_000) return Value.err(.num);
    const norm_year = @floor(total_months / 12);
    const norm_month = total_months - norm_year * 12 + 1;
    if (norm_year < 0 or norm_year > 9999) return Value.err(.num);

    const base = serial_date.serialFromDate(
        ctx.dateSystem(),
        @intFromFloat(norm_year),
        @intFromFloat(norm_month),
        1,
    ) catch return Value.err(.num);
    const serial = @as(f64, @floatFromInt(base)) + (d_raw - 1);
    if (serial < 0 or serial > @as(f64, @floatFromInt(serial_date.maxSerial(ctx.dateSystem())))) {
        return Value.err(.num);
    }
    return Value.num(serial);
}

fn fnTime(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const h = @trunc(numArg(args, 0));
    const m = @trunc(numArg(args, 1));
    const s = @trunc(numArg(args, 2));
    // Excel's range check is on the arguments, before they are summed:
    // `TIME(0,0,86400)` is `#NUM!` rather than tomorrow.
    if (h < 0 or h > 32767 or m < 0 or m > 32767 or s < 0 or s > 32767) {
        return Value.err(.num);
    }
    const secs = h * 3600 + m * 60 + s;
    // …and the sum wraps into a day rather than overflowing, which is
    // what makes `TIME(25,0,0)` 1:00 AM.
    const frac = @mod(secs, 86_400.0) / 86_400.0;
    return Value.num(frac);
}

fn fnYear(ctx: CallCtx, args: []const Value) FnError!Value {
    const d = dateOf(ctx, numArg(args, 0)) orelse return Value.err(.num);
    return Value.num(@floatFromInt(d.year));
}

fn fnMonth(ctx: CallCtx, args: []const Value) FnError!Value {
    const d = dateOf(ctx, numArg(args, 0)) orelse return Value.err(.num);
    return Value.num(@floatFromInt(d.month));
}

fn fnDay(ctx: CallCtx, args: []const Value) FnError!Value {
    // Serial 0 under the 1900 system is `1900-01-00`, so `DAY(0)` is
    // **0** — a day number no calendar has. It is what Excel answers,
    // and `serial_date` represents it rather than refusing (§5.4a).
    const d = dateOf(ctx, numArg(args, 0)) orelse return Value.err(.num);
    return Value.num(@floatFromInt(d.day));
}

fn fnHour(ctx: CallCtx, args: []const Value) FnError!Value {
    const t = clockOf(ctx, numArg(args, 0)) orelse return Value.err(.num);
    return Value.num(@floatFromInt(t.hour));
}

fn fnMinute(ctx: CallCtx, args: []const Value) FnError!Value {
    const t = clockOf(ctx, numArg(args, 0)) orelse return Value.err(.num);
    return Value.num(@floatFromInt(t.minute));
}

fn fnSecond(ctx: CallCtx, args: []const Value) FnError!Value {
    const t = clockOf(ctx, numArg(args, 0)) orelse return Value.err(.num);
    return Value.num(@floatFromInt(t.second));
}

/// The clock half of a serial.
///
/// The epoch does not change the ANSWER — a fraction of a day is the
/// same fraction under both — but it does change the DOMAIN, and that is
/// the half worth getting right: the 1904 system's last serial is 1 462
/// lower than the 1900 system's, so a serial between the two maxima is a
/// date in one workbook and out of range in the other. Reading its clock
/// while `YEAR` refuses it would be two answers about one cell.
fn clockOf(ctx: CallCtx, x: f64) ?serial_date.Time {
    const parts = serialParts(x) orelse return null;
    if (parts.days > serial_date.maxSerial(ctx.dateSystem())) return null;
    // A fraction that rounded up to the next midnight is 00:00:00 of
    // the following day, which is exactly what the carry means: the
    // clock reading is the same either way.
    return serial_date.timeFromFraction(parts.fraction);
}

fn fnWeekday(ctx: CallCtx, args: []const Value) FnError!Value {
    const parts = serialParts(numArg(args, 0)) orelse return Value.err(.num);
    const kind: i64 = if (args.len >= 2) blk: {
        const k = @trunc(numArg(args, 1));
        if (k < 1 or k > 17) return Value.err(.num);
        break :blk @intFromFloat(k);
    } else 1;

    // The day of week comes from the SERIAL, not from the calendar
    // date the serial denotes, and under the 1900 system those are two
    // different answers.
    //
    // 1900-02-29 never happened, but it occupies a serial, so serial
    // arithmetic and the proleptic calendar drift apart by one day
    // everywhere below the gap. Excel counts serials — `WEEKDAY(1)` is
    // **1, Sunday**, though 1900-01-01 was a Monday — and a workbook
    // whose `dddd` format says Sunday must not have a `WEEKDAY` that
    // says Monday. Above serial 60 the two agree again, which is why
    // the divergence is invisible in every date anyone actually uses.
    //
    // The 1904 system has no phantom day and therefore no drift; its
    // phase is simply different, because its serial 0 is a Friday.
    const phase: i64 = switch (ctx.dateSystem()) {
        .d1900 => 6, // serial 1 is a Sunday
        .d1904 => 5, // serial 0 is 1904-01-01, a Friday
    };
    const dow: i64 = @mod(@as(i64, parts.days) + phase, 7); // 0 = Sunday
    return Value.num(@floatFromInt(weekdayNumber(kind, dow)));
}

/// Excel's seventeen `return_type` codes, as arithmetic over a
/// Sunday-zero index rather than as a seventeen-row table: 1 and 17 are
/// Sunday-first one-based, 2 and 11 are Monday-first one-based, 3 is
/// Monday-first ZERO-based, and 12–16 walk the remaining start days.
fn weekdayNumber(kind: i64, dow: i64) i64 {
    return switch (kind) {
        1, 17 => dow + 1,
        2, 11 => @mod(dow + 6, 7) + 1,
        3 => @mod(dow + 6, 7),
        // 12 = Tuesday-first … 16 = Saturday-first.
        12, 13, 14, 15, 16 => @mod(dow + 7 - (kind - 10), 7) + 1,
        else => unreachable, // the caller range-checked
    };
}

fn fnEdate(ctx: CallCtx, args: []const Value) FnError!Value {
    return shiftMonths(ctx, args, .same_day);
}

fn fnEomonth(ctx: CallCtx, args: []const Value) FnError!Value {
    return shiftMonths(ctx, args, .last_day);
}

const MonthLanding = enum { same_day, last_day };

/// `EDATE` and `EOMONTH` are one walk with two landings, which is how
/// Excel documents them and the only difference the code has.
fn shiftMonths(ctx: CallCtx, args: []const Value, landing: MonthLanding) FnError!Value {
    const d = dateOf(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const months = @trunc(numArg(args, 1));
    if (@abs(months) > 1_000_000) return Value.err(.num);

    const total: f64 = @as(f64, @floatFromInt(d.year)) * 12 +
        @as(f64, @floatFromInt(d.month)) - 1 + months;
    const year_f = @floor(total / 12);
    if (year_f < 0 or year_f > 9999) return Value.err(.num);
    const year: i32 = @intFromFloat(year_f);
    const month: u8 = @intFromFloat(total - year_f * 12 + 1);

    const in_month = serial_date.daysInMonth(year, month);
    const day: u8 = switch (landing) {
        // Clamped, not overflowed: one month after January 31st is
        // February 28th (or 29th), because Excel's month arithmetic
        // lands inside the month it names.
        .same_day => @min(d.day, in_month),
        .last_day => in_month,
    };
    const serial = serial_date.serialFromDate(ctx.dateSystem(), year, month, day) catch
        return Value.err(.num);
    return Value.num(@floatFromInt(serial));
}

fn fnDateValue(ctx: CallCtx, args: []const Value) FnError!Value {
    const serial = serial_date.serialFromInvariantDate(
        ctx.dateSystem(),
        textArg(args, 0),
    ) catch |e| switch (e) {
        // §5.4b: a spelling whose MEANING depends on the locale is a
        // typed refusal, never a fabricated `#VALUE!`. Text that is not
        // a date at all is the ordinary Excel error, and the two stay
        // distinguishable — which is the whole point of the split.
        error.LocaleOrdered => return error.LocaleSensitiveInput,
        else => return Value.err(.value),
    };
    return Value.num(@floatFromInt(serial));
}

fn fnTimeValue(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const frac = serial_date.fractionFromInvariantTime(textArg(args, 0)) catch |e| switch (e) {
        error.LocaleOrdered => return error.LocaleSensitiveInput,
        else => return Value.err(.value),
    };
    return Value.num(frac);
}

fn fnToday(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = args;
    return Value.num(@floor(try ctx.nowSerial()));
}

fn fnNow(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = args;
    return Value.num(try ctx.nowSerial());
}

// ─── M8c / F3: the implementations ───────────────────────────────

fn fnClean(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = textArg(args, 0);
    var out: std.ArrayListUnmanaged(u8) = .empty;
    try out.ensureTotalCapacity(ctx.arena(), s.len);
    // Excel's CLEAN removes exactly the C0 controls 0–31 — not DEL,
    // not the C1 range CHAR can produce, not the non-breaking space
    // TRIM also keeps. A C0 byte cannot occur inside a multi-byte
    // UTF-8 sequence, so the byte filter IS the code-point filter.
    for (s) |b| {
        if (b >= 0x20) out.appendAssumeCapacity(b);
    }
    return .{ .scalar = .{ .text = try out.toOwnedSlice(ctx.arena()) } };
}

fn fnUnichar(ctx: CallCtx, args: []const Value) FnError!Value {
    const code_f = @trunc(numArg(args, 0));
    // Zero and the supra-Unicode range ask for no character and are
    // `#VALUE!`; a surrogate half asks for one UTF-8 cannot hold and
    // is `#N/A` — Excel's split, kept because the two are genuinely
    // different failures.
    if (code_f < 1 or code_f > 0x10FFFF) return Value.err(.value);
    const code: u21 = @intFromFloat(code_f);
    if (code >= 0xD800 and code <= 0xDFFF) return Value.err(.na);
    var buf: [4]u8 = undefined;
    const len = std.unicode.utf8Encode(code, &buf) catch unreachable;
    return .{ .scalar = .{ .text = try ctx.arena().dupe(u8, buf[0..len]) } };
}

fn fnUnicode(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const s = textArg(args, 0);
    if (s.len == 0) return Value.err(.value);
    // The first code point, raw — the question CODE's 256-entry table
    // cannot answer (M4f decision 12). The invalid-byte fallback is
    // CODE's own, so the pair stays total over hand-built values.
    const seq_len = std.unicode.utf8ByteSequenceLength(s[0]) catch 1;
    const cp: u21 = if (seq_len <= s.len)
        std.unicode.utf8Decode(s[0..seq_len]) catch s[0]
    else
        s[0];
    return Value.num(@floatFromInt(cp));
}

/// The shared front half of FIXED and DOLLAR: truncate the decimals
/// argument, refuse past Excel's 127-place cap, and fold a NEGATIVE
/// count into the value itself by rounding left of the point (ROUND's
/// own `.half_away`) — after which the derived format code only ever
/// spells zero or more real decimal places.
const FixedScale = union(enum) { ok: struct { x: f64, frac: usize }, out: Value };

fn fixedScale(ctx: CallCtx, n: f64, decimals: f64) FixedScale {
    const d = @trunc(decimals);
    if (d > 127) return .{ .out = Value.err(.value) };
    if (d < 0) {
        return switch (roundAt(ctx.rules(), n, d, .half_away)) {
            .number => |r| .{ .ok = .{ .x = r, .frac = 0 } },
            else => |rounded| .{ .out = .{ .scalar = rounded } },
        };
    }
    return .{ .ok = .{ .x = n, .frac = @intFromFloat(d) } };
}

/// FIXED and DOLLAR are TEXT with a derived format code — M8a's "one
/// derivation, byte-proven" carried forward: every digit they emit is
/// `numfmt_v1`'s, never a second formatter's. The code is built here
/// and parsed like any user code; it is grammar-clean by construction
/// (a digit run under 255 characters), so a refusal is unreachable.
fn renderDerivedCode(ctx: CallCtx, code: []const u8, n: f64) FnError![]const u8 {
    const a = ctx.arena();
    const parsed = switch (try numfmt.parse(a, code)) {
        .ok => |f| f,
        .refused => unreachable, // derived, never user-spelled
    };
    return numfmt.render(a, &parsed, .{ .number = n }, .{
        .date_system = ctx.dateSystem(),
    }) catch |e| switch (e) {
        error.OutOfMemory => error.OutOfMemory,
        error.SerialOutOfRange => unreachable, // no date tokens in a derived code
    };
}

/// "#,##0" or "0", then `frac` zeros behind a point. The buffer bounds
/// the 127-place cap: 1 + 5 + 1 + 127 < 160.
fn buildNumericCode(buf: *[160]u8, dollar: bool, grouped: bool, frac: usize) []const u8 {
    var len: usize = 0;
    if (dollar) {
        buf[len] = '$';
        len += 1;
    }
    const head: []const u8 = if (grouped) "#,##0" else "0";
    @memcpy(buf[len..][0..head.len], head);
    len += head.len;
    if (frac > 0) {
        buf[len] = '.';
        len += 1;
        @memset(buf[len..][0..frac], '0');
        len += frac;
    }
    return buf[0..len];
}

fn fnFixed(ctx: CallCtx, args: []const Value) FnError!Value {
    const scaled = switch (fixedScale(ctx, numArg(args, 0), optNum(args, 1, 2))) {
        .ok => |s| s,
        .out => |v| return v,
    };
    const no_commas = optBool(args, 2, false);
    var buf: [160]u8 = undefined;
    const code = buildNumericCode(&buf, false, !no_commas, scaled.frac);
    return producedText(try renderDerivedCode(ctx, code, scaled.x));
}

fn fnDollar(ctx: CallCtx, args: []const Value) FnError!Value {
    const scaled = switch (fixedScale(ctx, numArg(args, 0), optNum(args, 1, 2))) {
        .ok => |s| s,
        .out => |v| return v,
    };
    var buf: [160]u8 = undefined;
    const code = buildNumericCode(&buf, true, true, scaled.frac);
    // The parentheses are the negative section of the currency format
    // DOLLAR mirrors. Rendering |x| under the one positive section and
    // wrapping keeps the derived code short of `max_format_chars` at
    // every legal decimals count — a two-section spelling would not be.
    const digits = try renderDerivedCode(ctx, code, @abs(scaled.x));
    if (scaled.x < 0) {
        return producedText(try std.mem.concat(ctx.arena(), u8, &.{ "(", digits, ")" }));
    }
    return producedText(digits);
}

/// The first code point of a separator argument, as its byte slice —
/// Excel reads only the first character of NUMBERVALUE's separators.
fn firstCodePointSlice(s: []const u8) []const u8 {
    assert(s.len > 0);
    const len = std.unicode.utf8ByteSequenceLength(s[0]) catch 1;
    return s[0..@min(len, s.len)];
}

fn fnNumberValue(ctx: CallCtx, args: []const Value) FnError!Value {
    const raw = textArg(args, 0);
    // §5.4b's pin: omitted separators default to `.`/`,` — a recorded
    // divergence from Excel's locale defaults, because zlsx has no
    // locale to read them from.
    const dec_arg: []const u8 = if (args.len >= 2) textArg(args, 1) else ".";
    if (dec_arg.len == 0) return Value.err(.value);
    const dec = firstCodePointSlice(dec_arg);
    // One character cannot mean both things — but only two EXPLICIT
    // separators can collide. An explicit decimal separator that
    // happens to equal the DEFAULT group separator demotes the
    // default to "no grouping": `NUMBERVALUE("2,5",",")` is 2.5, not
    // an error, which is the function's whole reason to exist.
    const grp: ?[]const u8 = grp: {
        if (args.len >= 3) {
            const grp_arg = textArg(args, 2);
            if (grp_arg.len == 0) return Value.err(.value);
            const g = firstCodePointSlice(grp_arg);
            if (std.mem.eql(u8, dec, g)) return Value.err(.value);
            break :grp g;
        }
        if (std.mem.eql(u8, dec, ",")) break :grp null;
        break :grp ",";
    };

    const a = ctx.arena();
    // Whitespace vanishes wherever it stands — Excel's rule, and the
    // reason `NUMBERVALUE("1 000 000")` parses where VALUE errors.
    var cleaned: std.ArrayListUnmanaged(u8) = .empty;
    try cleaned.ensureTotalCapacity(a, raw.len);
    for (raw) |b| {
        if (b == ' ' or b == '\t') continue;
        cleaned.appendAssumeCapacity(b);
    }
    var s: []const u8 = cleaned.items;
    // The empty text is 0 — Excel's pinned answer, and the one case
    // where nothing parses into something.
    if (s.len == 0) return Value.num(0);

    // Trailing percents compound: each divides by 100 after the parse.
    var percents: usize = 0;
    while (std.mem.endsWith(u8, s, "%")) {
        s = s[0 .. s.len - 1];
        percents += 1;
    }
    if (s.len == 0) return Value.err(.value);

    // Normalize: group separators stand only left of the decimal
    // separator and vanish; the decimal separator stands at most once
    // and becomes `.`. Excel does not check the three-digit grouping,
    // and neither does this.
    var norm: std.ArrayListUnmanaged(u8) = .empty;
    try norm.ensureTotalCapacity(a, s.len);
    var seen_dec = false;
    var i: usize = 0;
    while (i < s.len) {
        if (std.mem.startsWith(u8, s[i..], dec)) {
            if (seen_dec) return Value.err(.value);
            seen_dec = true;
            norm.appendAssumeCapacity('.');
            i += dec.len;
            continue;
        }
        if (grp != null and std.mem.startsWith(u8, s[i..], grp.?)) {
            if (seen_dec) return Value.err(.value);
            i += grp.?.len;
            continue;
        }
        norm.appendAssumeCapacity(s[i]);
        i += 1;
    }

    // §5.3b's three-way split, inherited rather than redefined: the
    // normalized spelling goes through the SAME parse VALUE uses, so
    // numeric text is a number, non-numeric text is `#VALUE!`, and a
    // spelling that is numeric only under some other locale's
    // convention is the typed refusal.
    const parsed = value.parseDecimal(ctx.fidelity(), .function_arg, norm.items) catch |e| switch (e) {
        error.NotNumeric => return Value.err(.value),
        error.LocaleSensitive => return error.LocaleSensitiveInput,
    };
    var out = parsed;
    var p = percents;
    while (p > 0) : (p -= 1) out /= 100;
    return arith(out);
}

// ── the TEXTBEFORE family: one literal match enumerator, two cuts
//    and a splitter over it ──

/// A literal (never wildcard) delimiter occurrence, as byte offsets
/// into the ORIGINAL string.
const LiteralMatch = struct { start: usize, end: usize };

/// Byte offset where each code point of `s` begins; `starts[cps]` is
/// `s.len`. Invalid UTF-8 counts by bytes — the same fallback
/// `criteria.fold` takes, so the two maps can never disagree about a
/// hand-built value.
fn cpByteStarts(a: std.mem.Allocator, s: []const u8) ![]usize {
    var starts: std.ArrayListUnmanaged(usize) = .empty;
    const view = std.unicode.Utf8View.init(s) catch {
        const out = try a.alloc(usize, s.len + 1);
        for (out, 0..) |*o, i| o.* = i;
        return out;
    };
    var it = view.iterator();
    var i: usize = 0;
    while (it.nextCodepointSlice()) |cp| {
        try starts.append(a, i);
        i += cp.len;
    }
    try starts.append(a, i);
    return starts.toOwnedSlice(a);
}

/// Every non-overlapping occurrence of `needle` in `hay`, left to
/// right. `folded` selects §5.4b's comparator: the fold's positional
/// map converts folded hits back to original byte offsets, and a hit
/// that begins or ends inside an expansion has not matched whole
/// characters and does not count.
fn literalMatches(
    ctx: CallCtx,
    hay: []const u8,
    needle: []const u8,
    folded: bool,
) FnError![]LiteralMatch {
    assert(needle.len > 0);
    const a = ctx.arena();
    var out: std.ArrayListUnmanaged(LiteralMatch) = .empty;
    if (!folded) {
        var i: usize = 0;
        while (std.mem.indexOfPos(u8, hay, i, needle)) |at| {
            try out.append(a, .{ .start = at, .end = at + needle.len });
            i = at + needle.len;
        }
        return out.toOwnedSlice(a);
    }
    const fh = criteria.fold(a, ctx.collation().fold, hay) catch |e| switch (e) {
        error.OutOfMemory => return error.OutOfMemory,
        // The per-code-point fold cannot fail on the valid slices the
        // iterator hands it, and invalid UTF-8 takes the byte fallback.
        else => unreachable,
    };
    const fnd = criteria.fold(a, ctx.collation().fold, needle) catch |e| switch (e) {
        error.OutOfMemory => return error.OutOfMemory,
        else => unreachable,
    };
    const starts = try cpByteStarts(a, hay);
    var fo: usize = 0;
    while (std.mem.indexOfPos(u8, fh.bytes, fo, fnd.bytes)) |at| {
        const s_cp = fh.boundaryAt(@intCast(at));
        const e_cp = fh.boundaryAt(@intCast(at + fnd.bytes.len));
        if (s_cp != null and e_cp != null) {
            try out.append(a, .{ .start = starts[s_cp.?], .end = starts[e_cp.?] });
            fo = at + fnd.bytes.len;
        } else {
            fo = at + 1;
        }
    }
    return out.toOwnedSlice(a);
}

/// A 0-or-1 flag argument (`match_mode`, `match_end`). Null is
/// `#VALUE!` — Excel names exactly two modes.
fn flag01(args: []const Value, i: usize) ?bool {
    const v = @trunc(optNum(args, i, 0));
    if (v == 0) return false;
    if (v == 1) return true;
    return null;
}

fn textBeforeAfterImpl(ctx: CallCtx, args: []const Value, comptime after: bool) FnError!Value {
    const s = textArg(args, 0);
    const delim = textArg(args, 1);
    // The pinned frame (M8c decisions): an empty delimiter is
    // `#VALUE!`; instance 0 is `#VALUE!`; an instance past the text's
    // own length is `#VALUE!`; a delimiter merely not found at the
    // asked instance is `#N/A` — or the caller's own fallback.
    if (delim.len == 0) return Value.err(.value);
    const inst_f = @trunc(optNum(args, 2, 1));
    if (inst_f == 0) return Value.err(.value);
    if (@abs(inst_f) > @as(f64, @floatFromInt(codePointCount(s)))) return Value.err(.value);
    const folded = flag01(args, 3) orelse return Value.err(.value);
    const match_end = flag01(args, 4) orelse return Value.err(.value);

    const matches = try literalMatches(ctx, s, delim, folded);
    // `match_end` appends one zero-width instance at the end of the
    // text, for both directions — the "treat the end as a delimiter"
    // Excel documents.
    const total = matches.len + @intFromBool(match_end);
    const idx_f = if (inst_f > 0) inst_f - 1 else @as(f64, @floatFromInt(total)) + inst_f;
    if (idx_f < 0 or idx_f >= @as(f64, @floatFromInt(total))) {
        if (args.len >= 6) return .{ .scalar = try observedScalar(ctx, args[5]) };
        return Value.err(.na);
    }
    const idx: usize = @intFromFloat(idx_f);
    const m: LiteralMatch = if (idx < matches.len)
        matches[idx]
    else
        .{ .start = s.len, .end = s.len };
    // A slice of the argument, not produced text: a cut cannot be
    // longer than what it was cut from.
    return .{ .scalar = .{ .text = if (after) s[m.end..] else s[0..m.start] } };
}

fn fnTextBefore(ctx: CallCtx, args: []const Value) FnError!Value {
    return textBeforeAfterImpl(ctx, args, false);
}

fn fnTextAfter(ctx: CallCtx, args: []const Value) FnError!Value {
    return textBeforeAfterImpl(ctx, args, true);
}

/// Split `s` at `matches` into the segments between them, dropping
/// empty segments when asked — TEXTSPLIT's `ignore_empty`, applied on
/// both axes.
fn splitSegments(
    a: std.mem.Allocator,
    list: *std.ArrayListUnmanaged([]const u8),
    s: []const u8,
    matches: []const LiteralMatch,
    drop_empty: bool,
) !void {
    var prev: usize = 0;
    for (matches) |m| {
        const seg = s[prev..m.start];
        if (!drop_empty or seg.len > 0) try list.append(a, seg);
        prev = m.end;
    }
    const tail = s[prev..];
    if (!drop_empty or tail.len > 0) try list.append(a, tail);
}

fn fnTextSplit(ctx: CallCtx, args: []const Value) FnError!Value {
    const s = textArg(args, 0);
    const col_d = textArg(args, 1);
    const row_d: []const u8 = if (args.len >= 3) textArg(args, 2) else "";
    const ignore_empty = optBool(args, 3, false);
    const folded = flag01(args, 4) orelse return Value.err(.value);
    // The pad is used AS an element, never propagated: its default IS
    // `#N/A`, which is what a ragged split's missing cells answer.
    const pad: value.ScalarValue = if (args.len >= 6)
        try observedScalar(ctx, args[5])
    else
        value.ScalarValue.errorOf(.na);
    // Both delimiters absent leaves nothing to split by. One empty
    // delimiter beside a real one means "no split on this axis" —
    // which is how `TEXTSPLIT(text,,";")` spells rows-only.
    if (col_d.len == 0 and row_d.len == 0) return Value.err(.value);

    const a = ctx.arena();
    var row_slices: std.ArrayListUnmanaged([]const u8) = .empty;
    if (row_d.len > 0) {
        const rms = try literalMatches(ctx, s, row_d, folded);
        try splitSegments(a, &row_slices, s, rms, ignore_empty);
    } else {
        try row_slices.append(a, s);
    }

    var grid: std.ArrayListUnmanaged([]const []const u8) = .empty;
    var max_cols: usize = 0;
    for (row_slices.items) |row| {
        var fields: std.ArrayListUnmanaged([]const u8) = .empty;
        if (col_d.len > 0) {
            const cms = try literalMatches(ctx, row, col_d, folded);
            try splitSegments(a, &fields, row, cms, ignore_empty);
        } else if (!ignore_empty or row.len > 0) {
            try fields.append(a, row);
        }
        // Under `ignore_empty` a row with nothing left simply is not a
        // row — the same statement the fields make.
        if (fields.items.len == 0) continue;
        max_cols = @max(max_cols, fields.items.len);
        try grid.append(a, fields.items);
    }

    // Everything dropped: `Matrix.init` raises the empty rectangle and
    // the call boundary spells it `#CALC!`, like every empty DA result.
    var m = try value.Matrix.init(a, @intCast(grid.items.len), @intCast(max_cols));
    for (grid.items, 0..) |fields, r| {
        var c: usize = 0;
        while (c < max_cols) : (c += 1) {
            m.set(@intCast(r), @intCast(c), if (c < fields.len)
                .{ .text = fields[c] }
            else
                pad);
        }
    }
    return .{ .array = m };
}

// ── the date half: serials in, weekdays counted over SERIALS ──

/// Monday-zero weekday of a whole serial, counted over serials — the
/// SAME phase arithmetic `WEEKDAY` pinned at M4g decision 1, restated
/// here so no M8c function can disagree with `WEEKDAY` about what day
/// a serial is. Under the 1900 system this diverges from the proleptic
/// calendar below serial 61, deliberately and everywhere at once.
fn mondayDow(system: run_inputs.DateSystem, days: i32) u3 {
    const phase: i64 = switch (system) {
        .d1900 => 6, // serial 1 is a Sunday
        .d1904 => 5, // serial 0 is 1904-01-01, a Friday
    };
    const sunday_zero = @mod(@as(i64, days) + phase, 7);
    return @intCast(@mod(sunday_zero + 6, 7));
}

/// A whole-day serial argument for the date batch: truncated, domain
/// checked under the ACTIVE system — `clockOf`'s discipline. Null is
/// `#NUM!`.
fn wholeSerial(ctx: CallCtx, x: f64) ?i32 {
    const parts = serialParts(x) orelse return null;
    if (parts.days > serial_date.maxSerial(ctx.dateSystem())) return null;
    return parts.days;
}

fn fnDays(ctx: CallCtx, args: []const Value) FnError!Value {
    // DAYS(end, start) — end first, which is the one thing about DAYS
    // worth a fixture on its own.
    const end = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const start = wholeSerial(ctx, numArg(args, 1)) orelse return Value.err(.num);
    return Value.num(@floatFromInt(@as(i64, end) - @as(i64, start)));
}

fn lastDayOfMonth(d: serial_date.Date) bool {
    return d.day == serial_date.daysInMonth(d.year, d.month);
}

fn lastDayOfFeb(d: serial_date.Date) bool {
    return d.month == 2 and lastDayOfMonth(d);
}

/// The 30/360 day count DAYS360 and YEARFRAC's bases 0 and 4 all read
/// — ONE derivation, so the two functions can never disagree about a
/// month's length. US is the NASD variant as OpenFormula states it;
/// Excel's "ending date becomes the 1st of the next month" prose is
/// arithmetic-identical to leaving a 31 in place, so the shorter rule
/// is the one written.
fn days360Count(d1: serial_date.Date, d2: serial_date.Date, european: bool) i64 {
    var dd1: i64 = d1.day;
    var dd2: i64 = d2.day;
    if (european) {
        if (dd1 == 31) dd1 = 30;
        if (dd2 == 31) dd2 = 30;
    } else {
        if (lastDayOfFeb(d1) and lastDayOfFeb(d2)) dd2 = 30;
        if (lastDayOfFeb(d1)) dd1 = 30;
        if (dd2 == 31 and dd1 >= 30) dd2 = 30;
        if (dd1 == 31) dd1 = 30;
    }
    return (@as(i64, d2.year) - d1.year) * 360 +
        (@as(i64, d2.month) - d1.month) * 30 + (dd2 - dd1);
}

fn fnDays360(ctx: CallCtx, args: []const Value) FnError!Value {
    const d1 = dateOf(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const d2 = dateOf(ctx, numArg(args, 1)) orelse return Value.err(.num);
    const european = optBool(args, 2, false);
    return Value.num(@floatFromInt(days360Count(d1, d2, european)));
}

fn fnDatedif(ctx: CallCtx, args: []const Value) FnError!Value {
    const s_days = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const e_days = wholeSerial(ctx, numArg(args, 1)) orelse return Value.err(.num);
    if (s_days > e_days) return Value.err(.num);
    const sys = ctx.dateSystem();
    const d1 = serial_date.dateFromSerial(sys, s_days) catch return Value.err(.num);
    const d2 = serial_date.dateFromSerial(sys, e_days) catch return Value.err(.num);

    // The unit alphabet is ASCII by construction, and Excel accepts
    // `"ym"` and `"YM"` alike.
    const unit_raw = textArg(args, 2);
    if (unit_raw.len == 0 or unit_raw.len > 2) return Value.err(.num);
    var ubuf: [2]u8 = undefined;
    for (unit_raw, 0..) |b, i| ubuf[i] = std.ascii.toUpper(b);
    const unit = ubuf[0..unit_raw.len];

    // Complete months, borrowing one when the end's day has not yet
    // reached the start's — the quantity three of the six units share.
    var months_total: i64 = (@as(i64, d2.year) - d1.year) * 12 +
        (@as(i64, d2.month) - d1.month);
    if (d2.day < d1.day) months_total -= 1;

    if (std.mem.eql(u8, unit, "D")) {
        // Serial subtraction, like DAYS — not a calendar walk.
        return Value.num(@floatFromInt(@as(i64, e_days) - s_days));
    }
    if (std.mem.eql(u8, unit, "M")) return Value.num(@floatFromInt(months_total));
    if (std.mem.eql(u8, unit, "Y")) return Value.num(@floatFromInt(@divFloor(months_total, 12)));
    if (std.mem.eql(u8, unit, "YM")) return Value.num(@floatFromInt(@mod(months_total, 12)));
    if (std.mem.eql(u8, unit, "MD")) {
        // Excel's own algorithm, quirks included: a negative day gap
        // borrows the length of the month BEFORE the end date.
        var dd: i64 = @as(i64, d2.day) - d1.day;
        if (dd < 0) {
            var py: i32 = d2.year;
            var pm: i64 = @as(i64, d2.month) - 1;
            if (pm == 0) {
                pm = 12;
                py -= 1;
            }
            dd += serial_date.daysInMonth(py, @intCast(pm));
        }
        return Value.num(@floatFromInt(dd));
    }
    if (std.mem.eql(u8, unit, "YD")) {
        // The start, moved to the last same-side year boundary at or
        // before the end; a Feb 29 start clamps in a common year.
        var sy: i32 = d2.year;
        if (d2.month < d1.month or (d2.month == d1.month and d2.day < d1.day)) sy -= 1;
        const clamped: u8 = @min(d1.day, serial_date.daysInMonth(sy, d1.month));
        const anchor = serial_date.serialFromDate(sys, sy, d1.month, clamped) catch
            return Value.err(.num);
        return Value.num(@floatFromInt(@as(i64, e_days) - anchor));
    }
    return Value.err(.num);
}

fn fnYearfrac(ctx: CallCtx, args: []const Value) FnError!Value {
    var a_days = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    var b_days = wholeSerial(ctx, numArg(args, 1)) orelse return Value.err(.num);
    const basis_f = @trunc(optNum(args, 2, 0));
    if (basis_f < 0 or basis_f > 4) return Value.err(.num);
    const basis: u3 = @intFromFloat(basis_f);
    // Excel orders the endpoints itself, so the fraction is never
    // negative.
    if (a_days > b_days) std.mem.swap(i32, &a_days, &b_days);
    const sys = ctx.dateSystem();
    const d1 = serial_date.dateFromSerial(sys, a_days) catch return Value.err(.num);
    const d2 = serial_date.dateFromSerial(sys, b_days) catch return Value.err(.num);
    const actual: f64 = @floatFromInt(@as(i64, b_days) - a_days);

    switch (basis) {
        0 => return Value.num(@as(f64, @floatFromInt(days360Count(d1, d2, false))) / 360),
        4 => return Value.num(@as(f64, @floatFromInt(days360Count(d1, d2, true))) / 360),
        2 => return arith(actual / 360),
        3 => return arith(actual / 365),
        1 => {},
        else => unreachable, // range-checked above
    }

    // actual/actual's denominator, Excel's rule: within one nominal
    // year it is 366 exactly when the closed interval touches a
    // Feb 29 (a one-year same-date span in a leap year counts as
    // touching); across more it is the average length of every year
    // the interval touches.
    const within_one_year = d1.year == d2.year or
        (d2.year == d1.year + 1 and
            (d2.month < d1.month or (d2.month == d1.month and d2.day <= d1.day)));
    const den: f64 = den: {
        if (within_one_year) {
            if (d1.year == d2.year) {
                break :den if (serial_date.isLeapYear(d1.year)) 366 else 365;
            }
            for ([_]i32{ d1.year, d2.year }) |y| {
                if (!serial_date.isLeapYear(y)) continue;
                const feb29 = serial_date.serialFromDate(sys, y, 2, 29) catch continue;
                if (feb29 >= a_days and feb29 <= b_days) break :den 366;
            }
            break :den 365;
        }
        var sum: i64 = 0;
        var y = d1.year;
        while (y <= d2.year) : (y += 1) {
            sum += if (serial_date.isLeapYear(y)) 366 else 365;
        }
        const n_years: i64 = @as(i64, d2.year) - d1.year + 1;
        break :den @as(f64, @floatFromInt(sum)) / @as(f64, @floatFromInt(n_years));
    };
    return arith(actual / den);
}

/// The ISO week a whole serial falls in, arithmetic run in SERIAL
/// space: the week is the one of the serial's own Thursday, and the
/// Thursday's weekday comes from `mondayDow` — so ISO weeks and
/// `WEEKDAY` can never disagree about where a week starts. Null is out
/// of domain.
fn isoWeekOf(sys: run_inputs.DateSystem, days: i32) ?i64 {
    const mdow: i64 = mondayDow(sys, days);
    const thursday: i64 = @as(i64, days) - mdow + 3;
    const min_serial: i64 = switch (sys) {
        .d1900 => 1, // serial 0 is 1900-01-00, a day no week owns
        .d1904 => 0,
    };
    if (thursday < min_serial) {
        // The week closes the year BEFORE the epoch, whose serials do
        // not exist: its number is that year's last — 52 for 1899
        // (Jan 1 a Sunday), 53 for 1903 (Jan 1 a Thursday).
        return switch (sys) {
            .d1900 => 52,
            .d1904 => 53,
        };
    }
    const td = serial_date.dateFromSerial(sys, @intCast(thursday)) catch return null;
    const jan1 = serial_date.serialFromDate(sys, td.year, 1, 1) catch return null;
    return @divFloor(thursday - jan1, 7) + 1;
}

fn fnIsoWeekNum(ctx: CallCtx, args: []const Value) FnError!Value {
    const days = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const week = isoWeekOf(ctx.dateSystem(), days) orelse return Value.err(.num);
    return Value.num(@floatFromInt(week));
}

fn fnWeekNum(ctx: CallCtx, args: []const Value) FnError!Value {
    const days = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const rt_f = @trunc(optNum(args, 1, 1));
    if (rt_f < 1 or rt_f > 21) return Value.err(.num);
    const rt: i64 = @intFromFloat(rt_f);
    const sys = ctx.dateSystem();
    // Monday-zero index of the day each return type starts its week
    // on. System 1: week 1 is the week containing January 1st.
    const start: i64 = switch (rt) {
        1, 17 => 6, // Sunday
        2, 11 => 0, // Monday
        12 => 1,
        13 => 2,
        14 => 3,
        15 => 4,
        16 => 5,
        21 => {
            const week = isoWeekOf(sys, days) orelse return Value.err(.num);
            return Value.num(@floatFromInt(week));
        },
        else => return Value.err(.num),
    };
    const d = serial_date.dateFromSerial(sys, days) catch return Value.err(.num);
    const jan1 = serial_date.serialFromDate(sys, d.year, 1, 1) catch return Value.err(.num);
    const w0 = @mod(@as(i64, mondayDow(sys, jan1)) - start + 7, 7);
    return Value.num(@floatFromInt(@divFloor(@as(i64, days) - jan1 + w0, 7) + 1));
}

// ── NETWORKDAYS / WORKDAY: one weekend mask, one holiday set ──

const weekend_sat_sun: u7 = (1 << 5) | (1 << 6);

const WeekendArg = union(enum) { mask: u7, invalid, err: value.ScalarValue };

/// The `.INTL` weekend argument: a number picks one of Excel's
/// seventeen named weekends, a text mask spells one day at a time,
/// Monday first. `.invalid` is `#VALUE!`.
fn weekendArg(ctx: CallCtx, args: []const Value, i: usize) FnError!WeekendArg {
    if (args.len <= i) return .{ .mask = weekend_sat_sun };
    const s = try observedScalar(ctx, args[i]);
    switch (s) {
        // An omitted middle argument became blank; the default weekend
        // is what it means.
        .blank => return .{ .mask = weekend_sat_sun },
        .err => return .{ .err = s },
        .number => |n| {
            const k_f = @trunc(n);
            if (k_f >= 1 and k_f <= 7) {
                // 1 = Saturday+Sunday, and the pair walks one day
                // forward per code: 2 = Sunday+Monday … 7 = Friday+
                // Saturday.
                const k: i64 = @intFromFloat(k_f);
                const first: u3 = @intCast(@mod(k + 4, 7));
                const second: u3 = @intCast(@mod(@as(i64, first) + 1, 7));
                return .{ .mask = (@as(u7, 1) << first) | (@as(u7, 1) << second) };
            }
            if (k_f >= 11 and k_f <= 17) {
                // 11 = Sunday only, 12 = Monday … 17 = Saturday.
                const k: i64 = @intFromFloat(k_f);
                const day: u3 = @intCast(@mod(k - 12 + 7, 7));
                return .{ .mask = @as(u7, 1) << day };
            }
            return .invalid;
        },
        .text => |t| {
            if (t.len != 7) return .invalid;
            var mask: u7 = 0;
            for (t, 0..) |ch, di| switch (ch) {
                '1' => mask |= @as(u7, 1) << @intCast(di),
                '0' => {},
                else => return .invalid,
            };
            return .{ .mask = mask };
        },
        .boolean => return .invalid,
    }
}

const Holidays = union(enum) {
    ok: []const i32,
    bad_value,
    bad_serial,
    err: value.ScalarValue,
};

/// The holiday set: every numeric element's whole serial, sorted.
/// Errors propagate, text and logicals are `#VALUE!`, an out-of-domain
/// serial is `#NUM!`; blanks are a rectangular range's absent cells
/// and vanish. Duplicates survive here — the counting side skips them,
/// the walking side never counts a day twice anyway.
fn holidaySerials(ctx: CallCtx, args: []const Value, i: usize) FnError!Holidays {
    var list: std.ArrayListUnmanaged(i32) = .empty;
    if (args.len > i) {
        const g = (try gridOf(ctx, args[i])) orelse return .bad_value;
        var r: u32 = 0;
        while (r < g.rows) : (r += 1) {
            var c: u32 = 0;
            while (c < g.cols) : (c += 1) {
                const s = g.at(r, c);
                switch (s) {
                    .blank => {},
                    .err => return .{ .err = s },
                    .number => |n| {
                        const w = wholeSerial(ctx, n) orelse return .bad_serial;
                        try list.append(ctx.arena(), w);
                    },
                    .text, .boolean => return .bad_value,
                }
            }
        }
        std.mem.sort(i32, list.items, {}, std.sort.asc(i32));
    }
    return .{ .ok = list.items };
}

fn sortedContains(items: []const i32, key: i32) bool {
    var lo: usize = 0;
    var hi: usize = items.len;
    while (lo < hi) {
        const mid = lo + (hi - lo) / 2;
        if (items[mid] < key) lo = mid + 1 else hi = mid;
    }
    return lo < items.len and items[lo] == key;
}

/// Occurrences of the Monday-zero weekday `target` among the serials
/// [lo, hi] — closed form, no walk.
fn countDowInRange(sys: run_inputs.DateSystem, lo: i32, hi: i32, target: u3) i64 {
    if (lo > hi) return 0;
    const delta = @mod(@as(i64, target) - @as(i64, mondayDow(sys, lo)) + 7, 7);
    const first = @as(i64, lo) + delta;
    if (first > hi) return 0;
    return @divFloor(@as(i64, hi) - first, 7) + 1;
}

fn networkdaysCount(
    sys: run_inputs.DateSystem,
    mask: u7,
    start: i32,
    end: i32,
    holidays: []const i32,
) i64 {
    var lo = start;
    var hi = end;
    var sign: i64 = 1;
    // A later start counts the same days backwards — Excel's sign.
    if (lo > hi) {
        std.mem.swap(i32, &lo, &hi);
        sign = -1;
    }
    var total: i64 = 0;
    var w: u3 = 0;
    while (true) {
        if (mask & (@as(u7, 1) << w) == 0) total += countDowInRange(sys, lo, hi, w);
        if (w == 6) break;
        w += 1;
    }
    // Distinct holidays inside the span, standing on workdays. The
    // list arrives sorted, so "distinct" is one adjacent comparison.
    var prev: ?i32 = null;
    for (holidays) |h| {
        const dup = prev != null and prev.? == h;
        prev = h;
        if (dup or h < lo or h > hi) continue;
        if (mask & (@as(u7, 1) << mondayDow(sys, h)) == 0) total -= 1;
    }
    return sign * total;
}

fn fnNetworkdays(ctx: CallCtx, args: []const Value) FnError!Value {
    const a = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const b = wholeSerial(ctx, numArg(args, 1)) orelse return Value.err(.num);
    const hol = switch (try holidaySerials(ctx, args, 2)) {
        .ok => |h| h,
        .bad_value => return Value.err(.value),
        .bad_serial => return Value.err(.num),
        .err => |e| return .{ .scalar = e },
    };
    return Value.num(@floatFromInt(
        networkdaysCount(ctx.dateSystem(), weekend_sat_sun, a, b, hol),
    ));
}

fn fnNetworkdaysIntl(ctx: CallCtx, args: []const Value) FnError!Value {
    const a = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const b = wholeSerial(ctx, numArg(args, 1)) orelse return Value.err(.num);
    const mask = switch (try weekendArg(ctx, args, 2)) {
        .mask => |m| m,
        .invalid => return Value.err(.value),
        .err => |e| return .{ .scalar = e },
    };
    // "1111111" is a legal weekend HERE: a week with no workdays
    // counts zero of them. WORKDAY.INTL refuses it, because it could
    // never arrive.
    const hol = switch (try holidaySerials(ctx, args, 3)) {
        .ok => |h| h,
        .bad_value => return Value.err(.value),
        .bad_serial => return Value.err(.num),
        .err => |e| return .{ .scalar = e },
    };
    return Value.num(@floatFromInt(
        networkdaysCount(ctx.dateSystem(), mask, a, b, hol),
    ));
}

fn workdayWalk(
    ctx: CallCtx,
    mask: u7,
    start: i32,
    days_n: i64,
    holidays: []const i32,
) FnError!Value {
    // Zero moves nowhere, weekend start included — Excel returns the
    // start serial untouched.
    if (days_n == 0) return Value.num(@floatFromInt(start));
    if (mask == 0b1111111) return Value.err(.value);
    const sys = ctx.dateSystem();
    const max = serial_date.maxSerial(sys);
    var cur: i64 = start;
    var rem: i64 = if (days_n > 0) days_n else -days_n;
    const step: i64 = if (days_n > 0) 1 else -1;
    while (rem > 0) {
        cur += step;
        // Leaving the serial domain is `#NUM!`, and it bounds the walk.
        if (cur < 0 or cur > max) return Value.err(.num);
        const day: i32 = @intCast(cur);
        if (mask & (@as(u7, 1) << mondayDow(sys, day)) != 0) continue;
        if (sortedContains(holidays, day)) continue;
        rem -= 1;
    }
    return Value.num(@floatFromInt(cur));
}

fn fnWorkday(ctx: CallCtx, args: []const Value) FnError!Value {
    const start = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const n_f = @trunc(numArg(args, 1));
    const max_f: f64 = @floatFromInt(serial_date.maxSerial(ctx.dateSystem()));
    // More steps than the domain has days can never land inside it.
    if (@abs(n_f) > max_f) return Value.err(.num);
    const hol = switch (try holidaySerials(ctx, args, 2)) {
        .ok => |h| h,
        .bad_value => return Value.err(.value),
        .bad_serial => return Value.err(.num),
        .err => |e| return .{ .scalar = e },
    };
    return workdayWalk(ctx, weekend_sat_sun, start, @intFromFloat(n_f), hol);
}

fn fnWorkdayIntl(ctx: CallCtx, args: []const Value) FnError!Value {
    const start = wholeSerial(ctx, numArg(args, 0)) orelse return Value.err(.num);
    const n_f = @trunc(numArg(args, 1));
    const max_f: f64 = @floatFromInt(serial_date.maxSerial(ctx.dateSystem()));
    if (@abs(n_f) > max_f) return Value.err(.num);
    const mask = switch (try weekendArg(ctx, args, 2)) {
        .mask => |m| m,
        .invalid => return Value.err(.value),
        .err => |e| return .{ .scalar = e },
    };
    const hol = switch (try holidaySerials(ctx, args, 3)) {
        .ok => |h| h,
        .bad_value => return Value.err(.value),
        .bad_serial => return Value.err(.num),
        .err => |e| return .{ .scalar = e },
    };
    return workdayWalk(ctx, mask, start, @intFromFloat(n_f), hol);
}

// ─── F2-DA (M7a, §5.8a) ──────────────────────────────────────────

/// An optional trailing logical argument, mirroring `optNum`. A present
/// argument already ran the `.logical` slot class, so it is a boolean
/// (an error never reaches a `.propagate` implementation).
fn optBool(args: []const Value, i: usize, absent: bool) bool {
    if (args.len <= i) return absent;
    return args[i].scalar.boolean;
}

/// A ROWS/COLS count. Truncation toward zero is CHOOSE's rule (§5.3a);
/// negative is `#VALUE!` (spelled `null` here); a single dimension past
/// §9's matrix cap can never fit a matrix, so it takes the SAME
/// `error.TooManyCells` the cap itself raises and `invoke` maps to
/// `FormulaLimitExceeded` — which keeps the u32 cast total.
fn dimArg(x: f64) error{TooManyCells}!?u32 {
    const t = @trunc(x);
    if (t < 0) return null;
    if (t > @as(f64, @floatFromInt(value.max_matrix_cells + 1))) return error.TooManyCells;
    return @intFromFloat(t);
}

fn fnSequence(ctx: CallCtx, args: []const Value) FnError!Value {
    const rows = (try dimArg(numArg(args, 0))) orelse return Value.err(.value);
    const cols = (try dimArg(optNum(args, 1, 1))) orelse return Value.err(.value);
    const start = optNum(args, 2, 1);
    const step = optNum(args, 3, 1);
    // A zero extent is the empty rectangle; `Matrix.init` raises
    // `error.EmptyMatrix` and the call boundary spells it `#CALC!`.
    const m = try value.Matrix.init(ctx.arena(), rows, cols);
    for (m.cells, 0..) |*cell, i| {
        // The closed form `start + i·step`, not repeated addition, so
        // element (r,c) does not depend on the walk that reached it —
        // and a non-finite element is that element's `#NUM!`, not the
        // rectangle's.
        cell.* = value.arithmetic(ctx.rules(), start + @as(f64, @floatFromInt(i)) * step);
    }
    return .{ .array = m };
}

fn fnRandArray(ctx: CallCtx, args: []const Value) FnError!Value {
    const rows = (try dimArg(optNum(args, 0, 1))) orelse return Value.err(.value);
    const cols = (try dimArg(optNum(args, 1, 1))) orelse return Value.err(.value);
    const lo_arg = optNum(args, 2, 0);
    const hi_arg = optNum(args, 3, 1);
    const whole = optBool(args, 4, false);
    if (lo_arg > hi_arg) return Value.err(.value);

    const m = try value.Matrix.init(ctx.arena(), rows, cols);
    if (whole) {
        // RANDBETWEEN's bounds, per element: non-integer bounds move
        // INWARD, a range empty only after they moved is `#NUM!`, and
        // each element is ONE scaled draw — a rejection sampler would
        // draw a data-dependent number of times and take §5.6d's
        // counter with it.
        const lo = @ceil(lo_arg);
        const hi = @floor(hi_arg);
        if (lo > hi) return Value.err(.num);
        const span = hi - lo + 1;
        if (!std.math.isFinite(span)) return Value.err(.num);
        for (m.cells, 0..) |*cell, i| {
            // §5.6d: RANDARRAY elements draw by element ordinal.
            ctx.ev.opts.draws.key.element = @intCast(i);
            const u = try ctx.draw();
            cell.* = value.ScalarValue.fromArithmetic(@min(hi, lo + @floor(u * span)));
        }
    } else {
        const span = hi_arg - lo_arg;
        if (!std.math.isFinite(span)) return Value.err(.num);
        for (m.cells, 0..) |*cell, i| {
            ctx.ev.opts.draws.key.element = @intCast(i);
            const u = try ctx.draw();
            cell.* = value.arithmetic(ctx.rules(), lo_arg + u * span);
        }
    }
    return .{ .array = m };
}

fn fnTranspose(ctx: CallCtx, args: []const Value) FnError!Value {
    const g = (try gridOf(ctx, args[0])) orelse return Value.err(.value);
    var m = try value.Matrix.init(ctx.arena(), g.cols, g.rows);
    var r: u32 = 0;
    while (r < g.rows) : (r += 1) {
        var c: u32 = 0;
        while (c < g.cols) : (c += 1) m.set(c, r, g.at(r, c));
    }
    return .{ .array = m };
}

/// FILTER's `if_empty`: whatever the caller wrote, materialized the way
/// a value context would — a reference dereferences, everything else is
/// already a value.
fn ifEmptyValue(ctx: CallCtx, v: Value) FnError!Value {
    const g = (try gridOf(ctx, v)) orelse return Value.err(.value);
    return switch (g.src) {
        .scalar => |s| .{ .scalar = s },
        .matrix => |m| .{ .array = m },
    };
}

fn fnFilter(ctx: CallCtx, args: []const Value) FnError!Value {
    const g = (try gridOf(ctx, args[0])) orelse return Value.err(.value);
    const inc = (try gridOf(ctx, args[1])) orelse return Value.err(.value);

    // The include vector names ROWS when it runs down a column and
    // COLUMNS when it runs across a row; a 2-D include or a length
    // mismatch is `#VALUE!`.
    const by_rows = inc.cols == 1 and inc.rows == g.rows;
    const by_cols = !by_rows and inc.rows == 1 and inc.cols == g.cols;
    if (!by_rows and !by_cols) return Value.err(.value);
    const n: u32 = if (by_rows) g.rows else g.cols;

    const keep = try ctx.arena().alloc(bool, n);
    var kept: u32 = 0;
    for (keep, 0..) |*k, i| {
        const s = if (by_rows) inc.at(@intCast(i), 0) else inc.at(0, @intCast(i));
        // Excel's condition coercion, per element: an error in the
        // include is the whole answer, text refuses, blank is FALSE.
        switch (try ctx.ev.toLogical(s)) {
            .b => |b| {
                k.* = b;
                kept += @intFromBool(b);
            },
            .err => |e| return .{ .scalar = e },
        }
    }
    if (kept == 0) {
        // The third argument is what an empty result answers; without
        // one the empty matrix meets the call boundary and becomes
        // `#CALC!` (§5.3a).
        if (args.len >= 3 and args[2] != .missing_arg) return ifEmptyValue(ctx, args[2]);
        return error.EmptyMatrix;
    }
    var m = try value.Matrix.init(
        ctx.arena(),
        if (by_rows) kept else g.rows,
        if (by_rows) g.cols else kept,
    );
    var out: u32 = 0;
    for (keep, 0..) |k, i| {
        if (!k) continue;
        if (by_rows) {
            var c: u32 = 0;
            while (c < g.cols) : (c += 1) m.set(out, c, g.at(@intCast(i), c));
        } else {
            var r: u32 = 0;
            while (r < g.rows) : (r += 1) m.set(r, out, g.at(r, @intCast(i)));
        }
        out += 1;
    }
    return .{ .array = m };
}

/// A per-element sort key: the scalar plus, for text, its fold —
/// computed once, so the comparator below allocates nothing and cannot
/// fail mid-sort.
const SortKey = struct {
    s: value.ScalarValue,
    folded: []const u8 = "",
};

fn sortKeyOf(ctx: CallCtx, s: value.ScalarValue) FnError!SortKey {
    return .{
        .s = s,
        .folded = switch (s) {
            .text => |t| ctx.collation().fold(ctx.arena(), t) catch |e| {
                if (e == error.OutOfMemory) return error.OutOfMemory;
                // The injected fold is `collation_v1`'s; nothing else it
                // could report is a value outcome (the evaluator's own
                // comparator narrows the same way).
                return error.MalformedInput;
            },
            else => "",
        },
    };
}

/// §5.3b's SORT column as one ascending preorder: blank first, then
/// number < text < logical (`crossTypeRank`), errors pinned last.
fn sortClass(s: value.ScalarValue) u3 {
    return switch (s) {
        .blank => 0,
        .number => 1,
        .text => 2,
        .boolean => 3,
        .err => 4,
    };
}

/// Fold-equal text is EQUAL here (`collation_v1`), and blanks and
/// errors tie among themselves — the stable sort's source order is the
/// only tie-break (`value.sort_tiebreak_policy`), visibly outside this
/// comparator.
fn cmpSortKeys(a: SortKey, b: SortKey) std.math.Order {
    const ca = sortClass(a.s);
    const cb = sortClass(b.s);
    if (ca != cb) return std.math.order(ca, cb);
    return switch (a.s) {
        .blank, .err => .eq,
        .number => |x| std.math.order(x, b.s.number),
        .text => std.mem.order(u8, a.folded, b.folded),
        .boolean => |x| if (x == b.s.boolean) .eq else if (x) .gt else .lt,
    };
}

/// Equality for UNIQUE: the same preorder's `.eq`, except errors —
/// UNIQUE distinguishes `#REF!` from `#N/A` where SORT only pins their
/// position.
fn eqSortKeys(a: SortKey, b: SortKey) bool {
    if (sortClass(a.s) != sortClass(b.s)) return false;
    return switch (a.s) {
        .blank => true,
        .number => |x| x == b.s.number,
        .text => std.mem.eql(u8, a.folded, b.folded),
        .boolean => |x| x == b.s.boolean,
        .err => |e| e.eql(b.s.err),
    };
}

/// The multi-level permutation comparator SORT and SORTBY share. Keys
/// are level-major (`keys[level*n + pos]`); a descending level flips
/// every non-tie answer and nothing else.
const SortCtx = struct {
    keys: []const SortKey,
    orders: []const i2,
    n: usize,

    fn lessThan(self: SortCtx, a: u32, b: u32) bool {
        for (self.orders, 0..) |ord, lvl| {
            const c = cmpSortKeys(self.keys[lvl * self.n + a], self.keys[lvl * self.n + b]);
            if (c == .eq) continue;
            return if (ord > 0) c == .lt else c == .gt;
        }
        return false;
    }
};

/// A scalar-or-vector numeric argument (SORT's index and order): the
/// elements as numbers, or null where the shape is not a vector or an
/// element is not a number — both `#VALUE!` at the caller.
fn numVectorOf(ctx: CallCtx, v: Value) FnError!?[]const f64 {
    const g = (try gridOf(ctx, v)) orelse return null;
    const vec = vectorOf(g) orelse return null;
    const out = try ctx.arena().alloc(f64, vec.len);
    for (out, 0..) |*x, i| {
        const s = vec.at(@intCast(i));
        if (s != .number) return null;
        x.* = s.number;
    }
    return out;
}

fn orderOf(x: f64) ?i2 {
    if (x == 1) return 1;
    if (x == -1) return -1;
    return null;
}

fn fnSort(ctx: CallCtx, args: []const Value) FnError!Value {
    const g = (try gridOf(ctx, args[0])) orelse return Value.err(.value);
    const by_col = optBool(args, 3, false);
    const n: u32 = if (by_col) g.cols else g.rows;
    const bound: u32 = if (by_col) g.rows else g.cols;

    const one = [1]f64{1};
    const raw_indices: []const f64 = if (args.len >= 2 and args[1] != .missing_arg)
        (try numVectorOf(ctx, args[1])) orelse return Value.err(.value)
    else
        &one;
    const raw_orders: []const f64 = if (args.len >= 3 and args[2] != .missing_arg)
        (try numVectorOf(ctx, args[2])) orelse return Value.err(.value)
    else
        &one;
    const levels = raw_indices.len;
    // A single order broadcasts over every level; otherwise the two
    // vectors pair one-to-one.
    if (raw_orders.len != 1 and raw_orders.len != levels) return Value.err(.value);

    const orders = try ctx.arena().alloc(i2, levels);
    for (orders, 0..) |*o, lvl| {
        const x = raw_orders[if (raw_orders.len == 1) 0 else lvl];
        o.* = orderOf(x) orelse return Value.err(.value);
    }
    const keys = try ctx.arena().alloc(SortKey, levels * n);
    for (raw_indices, 0..) |raw_ix, lvl| {
        const t = @trunc(raw_ix);
        if (t < 1 or t > @as(f64, @floatFromInt(bound))) return Value.err(.value);
        const ix: u32 = @intFromFloat(t - 1);
        var i: u32 = 0;
        while (i < n) : (i += 1) {
            const s = if (by_col) g.at(ix, i) else g.at(i, ix);
            keys[lvl * n + i] = try sortKeyOf(ctx, s);
        }
    }
    const perm = try ctx.arena().alloc(u32, n);
    for (perm, 0..) |*p, i| p.* = @intCast(i);
    std.sort.block(u32, perm, SortCtx{ .keys = keys, .orders = orders, .n = n }, SortCtx.lessThan);

    var m = try value.Matrix.init(ctx.arena(), g.rows, g.cols);
    for (perm, 0..) |src, dst| {
        var j: u32 = 0;
        while (j < bound) : (j += 1) {
            if (by_col) {
                m.set(j, @intCast(dst), g.at(j, src));
            } else {
                m.set(@intCast(dst), j, g.at(src, j));
            }
        }
    }
    return .{ .array = m };
}

fn fnSortBy(ctx: CallCtx, args: []const Value) FnError!Value {
    const g = (try gridOf(ctx, args[0])) orelse return Value.err(.value);
    // by/order pairs: by₁ [order₁ by₂ order₂ …]. A trailing by without
    // an order sorts ascending.
    // `min = 2` guarantees at least one pair, so `keys` is always set
    // by the first iteration below.
    const levels = args.len / 2;
    assert(levels >= 1);
    const orders = try ctx.arena().alloc(i2, levels);
    var by_col = false;
    var n: u32 = 0;
    var keys: []SortKey = undefined;
    for (0..levels) |lvl| {
        const bg = (try gridOf(ctx, args[1 + 2 * lvl])) orelse return Value.err(.value);
        const down = bg.cols == 1 and bg.rows == g.rows;
        const across = !down and bg.rows == 1 and bg.cols == g.cols;
        if (!down and !across) return Value.err(.value);
        if (lvl == 0) {
            // The first by-vector decides the axis; the rest must run
            // the same way.
            by_col = across;
            n = if (across) g.cols else g.rows;
            keys = try ctx.arena().alloc(SortKey, levels * n);
        } else if (across != by_col) return Value.err(.value);
        var i: u32 = 0;
        while (i < n) : (i += 1) {
            keys[lvl * n + i] = try sortKeyOf(ctx, if (across) bg.at(0, i) else bg.at(i, 0));
        }
        const oi = 2 + 2 * lvl;
        const x = if (args.len > oi) numArg(args, oi) else 1;
        orders[lvl] = orderOf(x) orelse return Value.err(.value);
    }
    const perm = try ctx.arena().alloc(u32, n);
    for (perm, 0..) |*p, i| p.* = @intCast(i);
    std.sort.block(u32, perm, SortCtx{ .keys = keys, .orders = orders, .n = n }, SortCtx.lessThan);

    var m = try value.Matrix.init(ctx.arena(), g.rows, g.cols);
    const bound: u32 = if (by_col) g.rows else g.cols;
    for (perm, 0..) |src, dst| {
        var j: u32 = 0;
        while (j < bound) : (j += 1) {
            if (by_col) {
                m.set(j, @intCast(dst), g.at(j, src));
            } else {
                m.set(@intCast(dst), j, g.at(src, j));
            }
        }
    }
    return .{ .array = m };
}

fn fnUnique(ctx: CallCtx, args: []const Value) FnError!Value {
    const g = (try gridOf(ctx, args[0])) orelse return Value.err(.value);
    const by_col = optBool(args, 1, false);
    const once = optBool(args, 2, false);
    const n: u32 = if (by_col) g.cols else g.rows;
    const w: u32 = if (by_col) g.rows else g.cols;

    // Fold every text element once; row equality is then allocation-free.
    const keys = try ctx.arena().alloc(SortKey, @as(usize, n) * w);
    {
        var i: u32 = 0;
        while (i < n) : (i += 1) {
            var j: u32 = 0;
            while (j < w) : (j += 1) {
                const s = if (by_col) g.at(j, i) else g.at(i, j);
                keys[@as(usize, i) * w + j] = try sortKeyOf(ctx, s);
            }
        }
    }
    // Keep-first order, counted for `exactly_once`.
    const first_of = try ctx.arena().alloc(u32, n);
    const counts = try ctx.arena().alloc(u32, n);
    var uniq_n: u32 = 0;
    var i: u32 = 0;
    outer: while (i < n) : (i += 1) {
        var u: u32 = 0;
        while (u < uniq_n) : (u += 1) {
            var same = true;
            var j: u32 = 0;
            while (j < w) : (j += 1) {
                if (!eqSortKeys(
                    keys[@as(usize, first_of[u]) * w + j],
                    keys[@as(usize, i) * w + j],
                )) {
                    same = false;
                    break;
                }
            }
            if (same) {
                counts[u] += 1;
                continue :outer;
            }
        }
        first_of[uniq_n] = i;
        counts[uniq_n] = 1;
        uniq_n += 1;
    }
    var out_n: u32 = 0;
    for (0..uniq_n) |u| {
        if (!once or counts[u] == 1) out_n += 1;
    }
    // `exactly_once` over a grid with no singletons is the empty
    // rectangle — `#CALC!` at the call boundary.
    if (out_n == 0) return error.EmptyMatrix;
    var m = try value.Matrix.init(
        ctx.arena(),
        if (by_col) g.rows else out_n,
        if (by_col) out_n else g.cols,
    );
    var dst: u32 = 0;
    for (0..uniq_n) |u| {
        if (once and counts[u] != 1) continue;
        const src = first_of[u];
        var j: u32 = 0;
        while (j < w) : (j += 1) {
            if (by_col) {
                m.set(j, dst, g.at(j, src));
            } else {
                m.set(dst, j, g.at(src, j));
            }
        }
        dst += 1;
    }
    return .{ .array = m };
}

// ─── M9c1 / F4a-TVM: the implementations ─────────────────────────
//
// One equation, one exponential spelling. Every function below reads
// the compounding factor and the annuity factor through the same two
// helpers, and both are spelled over `log1p`/`expm1` rather than
// `pow(1+r, n)` — not style: the annuity factor `((1+r)^n − 1)/r`
// cancels catastrophically near r = 0 under the naive spelling, and
// `RATE`'s Newton walk *lives* near r = 0 whenever the true rate is
// small (a residual noisy at 1e-6 relative stalls the step test and
// turns a clean root into a fake `#NUM!`). The domain this spelling
// carries is 1 + r > 0; at and below −1 the arithmetic goes non-finite
// and N4a answers `#NUM!` — a recorded pin for the parked oracle leg,
// beside the two spelled-out zero denominators that answer `#DIV/0!`
// (the rate-0 arms divide by `nper` and by `pmt`, and the general PMT
// arm divides by the annuity factor; a denominator that IS zero is
// Excel's division by zero, not a domain surprise).
//
// Failure planes, pinned (spec_pinned — the §8.2 leg arbitrates):
//   - explicit zero denominator → `#DIV/0!`
//   - any other non-finite intermediate → `#NUM!` (N4a)
//   - `IPMT`/`PPMT` with per < 1 or per > nper → `#NUM!`
//   - `NPER` outside the log domain, `RATE` with nper ≤ 0 → `#NUM!`
//   - solver domain/convergence failure → `#NUM!` (the M9c1 row's own
//     words); budget exhaustion and cancellation stay REFUSALS.
//   - a nonzero `type` means beginning-of-period — OpenFormula's
//     reading (`type ≠ 0`), not a 0/1 gate.

// A trailing slot the caller left off entirely reads through the text
// batch's `optNum` above — same rule, same reason (`PMT(r,n,pv,,1)`'s
// explicitly empty slot became blank and then 0 in the dispatcher, and
// Excel agrees). Only `RATE`'s guess distinguishes absent (0.1) from
// empty (a guess of 0, and 0 is a legal place to start Newton from).

/// `type ≠ 0` — payments at the beginning of each period.
fn tvmBegin(args: []const Value, i: usize) bool {
    return optNum(args, i, 0) != 0;
}

/// `(1+r)^n`, spelled `exp(n·log1p(r))`.
fn tvmPow(rate: f64, n: f64) f64 {
    return @exp(n * std.math.log1p(rate));
}

/// `(1 + r·type)·((1+r)^n − 1)/r` — the annuity factor. Caller
/// guarantees r ≠ 0 (the r = 0 limit is each function's own arm).
fn tvmAnnuity(rate: f64, n: f64, begin: bool) f64 {
    const growth = std.math.expm1(n * std.math.log1p(rate));
    const lead: f64 = if (begin) 1 + rate else 1;
    return lead * growth / rate;
}

/// PMT's closed form; null is the spelled-out zero denominator.
fn pmtValue(rate: f64, nper: f64, pv: f64, fv: f64, begin: bool) ?f64 {
    if (rate == 0) {
        if (nper == 0) return null;
        return -(pv + fv) / nper;
    }
    const denom = tvmAnnuity(rate, nper, begin);
    if (denom == 0) return null;
    return -(pv * tvmPow(rate, nper) + fv) / denom;
}

/// FV's closed form — also `IPMT`'s balance engine: the balance before
/// payment `per` IS the future value after `per − 1` of them.
fn fvValue(rate: f64, nper: f64, pmt: f64, pv: f64, begin: bool) f64 {
    if (rate == 0) return -(pv + pmt * nper);
    return -(pv * tvmPow(rate, nper) + pmt * tvmAnnuity(rate, nper, begin));
}

/// The interest share of payment `per`, given the payment. Zero at a
/// zero rate, and zero for the first beginning-of-period payment —
/// nothing has accrued when the first advance payment is due.
fn ipmtGiven(rate: f64, per: f64, pmt: f64, pv: f64, begin: bool) f64 {
    if (rate == 0) return 0;
    if (begin and per == 1) return 0;
    const balance = fvValue(rate, per - 1, pmt, pv, begin);
    const interest = balance * rate;
    return if (begin) interest / (1 + rate) else interest;
}

fn fnPmt(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const rate = numArg(args, 0);
    const nper = numArg(args, 1);
    const pv = numArg(args, 2);
    const fv = optNum(args, 3, 0);
    const begin = tvmBegin(args, 4);
    const p = pmtValue(rate, nper, pv, fv, begin) orelse return Value.err(.div0);
    return arith(p);
}

fn fnIpmt(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const rate = numArg(args, 0);
    const per = numArg(args, 1);
    const nper = numArg(args, 2);
    const pv = numArg(args, 3);
    const fv = optNum(args, 4, 0);
    const begin = tvmBegin(args, 5);
    if (per < 1 or per > nper) return Value.err(.num);
    const p = pmtValue(rate, nper, pv, fv, begin) orelse return Value.err(.div0);
    return arith(ipmtGiven(rate, per, p, pv, begin));
}

fn fnPpmt(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const rate = numArg(args, 0);
    const per = numArg(args, 1);
    const nper = numArg(args, 2);
    const pv = numArg(args, 3);
    const fv = optNum(args, 4, 0);
    const begin = tvmBegin(args, 5);
    if (per < 1 or per > nper) return Value.err(.num);
    // The principal share is the payment MINUS the interest share —
    // subtraction rather than a third closed form, so the identity
    // `PPMT + IPMT = PMT` is exact by construction and a fixture can
    // pin it at zero.
    const p = pmtValue(rate, nper, pv, fv, begin) orelse return Value.err(.div0);
    return arith(p - ipmtGiven(rate, per, p, pv, begin));
}

fn fnPv(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const rate = numArg(args, 0);
    const nper = numArg(args, 1);
    const pmt = numArg(args, 2);
    const fv = optNum(args, 3, 0);
    const begin = tvmBegin(args, 4);
    if (rate == 0) return arith(-(fv + pmt * nper));
    return arith(-(fv + pmt * tvmAnnuity(rate, nper, begin)) / tvmPow(rate, nper));
}

fn fnFv(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const rate = numArg(args, 0);
    const nper = numArg(args, 1);
    const pmt = numArg(args, 2);
    const pv = optNum(args, 3, 0);
    const begin = tvmBegin(args, 4);
    return arith(fvValue(rate, nper, pmt, pv, begin));
}

fn fnNper(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const rate = numArg(args, 0);
    const pmt = numArg(args, 1);
    const pv = numArg(args, 2);
    const fv = optNum(args, 3, 0);
    const begin = tvmBegin(args, 4);
    if (rate == 0) {
        if (pmt == 0) return Value.err(.div0);
        return arith(-(pv + fv) / pmt);
    }
    if (rate <= -1) return Value.err(.num);
    // n = log((m − fv)/(m + pv)) / log(1+r), m = pmt·(1+r·type)/r.
    const lead: f64 = if (begin) 1 + rate else 1;
    const m = pmt * lead / rate;
    const ratio = (m - fv) / (m + pv);
    // Everything the logarithm cannot take — a non-positive ratio, a
    // zero denominator's infinity — is one #NUM!: the loan cannot be
    // paid off, which is what Excel's answer means.
    if (!std.math.isFinite(ratio) or ratio <= 0) return Value.err(.num);
    return arith(@log(ratio) / std.math.log1p(rate));
}

/// `RATE`'s residual — the TVM equation and its derivative in r, with
/// the removable point at r = 0 written as its own arm so Newton can
/// walk THROUGH zero (the true rate of a break-even schedule IS zero,
/// and a residual that divides by r would hand the solver a hole
/// exactly where the root sits).
const RateResidual = struct {
    nper: f64,
    pmt: f64,
    pv: f64,
    fv: f64,
    begin: bool,

    fn eval(self: *const RateResidual, r: f64) solve.Fdf {
        const n = self.nper;
        const t: f64 = if (self.begin) 1 else 0;
        if (r == 0) {
            return .{
                .f = self.pv + self.pmt * n + self.fv,
                .df = self.pv * n + self.pmt * (t * n + n * (n - 1) / 2),
            };
        }
        const growth = std.math.expm1(n * std.math.log1p(r)); // (1+r)^n − 1
        const g = growth + 1; // (1+r)^n
        const a = growth / r;
        const lead = 1 + r * t;
        const gm1 = tvmPow(r, n - 1); // (1+r)^(n−1)
        const da = (n * gm1 * r - growth) / (r * r);
        return .{
            .f = self.pv * g + self.pmt * lead * a + self.fv,
            .df = self.pv * n * gm1 + self.pmt * (t * a + lead * da),
        };
    }
};

fn fnRate(ctx: CallCtx, args: []const Value) FnError!Value {
    const nper = numArg(args, 0);
    const pmt = numArg(args, 1);
    const pv = numArg(args, 2);
    const fv = optNum(args, 3, 0);
    const begin = tvmBegin(args, 4);
    // Absent → Excel's 0.1. An explicitly empty slot is a guess of 0,
    // which the residual's r = 0 arm makes a legal place to start.
    const guess = optNum(args, 5, 0.1);
    if (nper <= 0) return Value.err(.num);
    const residual: RateResidual = .{ .nper = nper, .pmt = pmt, .pv = pv, .fv = fv, .begin = begin };
    const r = solve.newton(&residual, RateResidual.eval, guess, -1.0, ctx.work()) catch |e| switch (e) {
        // The semantic outcomes: no root the guess can reach is
        // Excel's #NUM!, a value.
        error.BadDomain, error.NoConvergence => return Value.err(.num),
        // The resource outcomes stay refusals — the M5b split between
        // "the equation says no" and "the run was not allowed to
        // finish", held at the solver boundary.
        error.LimitExceeded => return error.LimitExceeded,
        error.Cancelled => return error.Cancelled,
    };
    return arith(r);
}

// ─── M9c2 / F4a-flows: the implementations ───────────────────────
//
// Two discount spellings, on purpose. `NPV` and `IRR` discount by
// POSITION — integer powers of (1+r), accumulated by multiplication,
// so a rate below −1 alternates sign and stays an answer (Excel
// computes it) and the one impossible denominator is r = −1 exactly,
// a spelled-out `#DIV/0!`. `XNPV` and `XIRR` discount by DATE — a
// continuous exponent (d − d₀)/365 through the batch's `log1p`/`expm1`
// spelling, whose domain is 1 + r > 0; at and below −1 the arithmetic
// goes non-finite and N4a answers `#NUM!` with no explicit gate.
//
// The fold is §5.3c's, through `collectNumbers` — `SUM`'s
// range/direct split verbatim, first error in §5.6a order wins — and
// the numbers that exist are the schedule: a text cell inside an NPV
// range consumes no period, and XNPV/XIRR pair flows to dates by
// position AFTER each side folded (counts must then agree, or #NUM!).
// Dates are `wholeSerial`'s discipline — truncated, domain-checked
// under the ACTIVE epoch, `#NUM!` outside it (the date batch's plane,
// held over XNPV's doc-page `#VALUE!` for the one rulebook) — and
// every date on or after the first, which anchors the day count.
//
// IRR and XIRR are the row's two solver consumers: `solve.newton`
// exactly as `RATE` drives it — guess 0.1 when absent and 0 when
// explicitly empty, domain −1, the same 4-unit iterations on the same
// `WorkBudget` — after Excel's documented precondition that a
// one-signed schedule has no root (`#NUM!` before any iteration).
//
// The depreciation four are closed forms. Failure planes per M9c1's
// pin: the spelled-out zero denominators answer `#DIV/0!` (`SLN`'s
// life; `DB`'s cost under `salvage/cost` and life under `1/life`),
// a period outside [1, life] answers `#NUM!` (IPMT's own bounds pin,
// which is also why `SYD` and `DDB` have NO `#DIV/0!` plane — the
// bounds force life ≥ 1 and their denominators cannot be zero), and
// every other non-finite is `#NUM!` (N4a): a negative `salvage/cost`
// under a fractional exponent refuses itself, and `DDB`'s cap algebra
// answers 0 for a factor or salvage Excel's prose calls invalid —
// arithmetic over intuition, the negative-NPER lesson applied.

fn fnNpv(ctx: CallCtx, args: []const Value) FnError!Value {
    const rate = numArg(args, 0);
    const flows = switch (try collectNumbers(ctx, args[1..])) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    // Each accepted flow advances one period: the i-th number found is
    // discounted by (1+r)^i, i from 1 — the first flow is one period
    // out, which is NPV's documented difference from PV.
    var total: f64 = 0;
    var factor: f64 = 1;
    for (flows) |v| {
        factor *= 1 + rate;
        if (factor == 0) return Value.err(.div0);
        total += v / factor;
    }
    return arith(total);
}

/// IRR's residual — NPV over flow index at rate r, and its derivative
/// in r. Position IS time here, with flow 0 undiscounted: IRR's
/// schedule starts today where NPV's starts one period out, and the
/// two conventions are each function's documented own.
const IrrResidual = struct {
    flows: []const f64,

    fn eval(self: *const IrrResidual, r: f64) solve.Fdf {
        // The solver's domain keeps 1 + r > 0, so u is finite.
        const u = 1 / (1 + r);
        var f: f64 = 0;
        var df: f64 = 0;
        var w: f64 = 1; // (1+r)^(−i)
        for (self.flows, 0..) |v, i| {
            f += v * w;
            df -= @as(f64, @floatFromInt(i)) * v * w * u;
            w *= u;
        }
        return .{ .f = f, .df = df };
    }
};

/// Excel's documented precondition for both rate solvers: a one-signed
/// schedule discounts to zero at no rate, and saying so costs less
/// than 128 iterations of proving it.
fn mixedSigns(flows: []const f64) bool {
    var has_pos = false;
    var has_neg = false;
    for (flows) |v| {
        if (v > 0) has_pos = true;
        if (v < 0) has_neg = true;
    }
    return has_pos and has_neg;
}

/// The one way a solver outcome leaves this batch: roots are answers,
/// the semantic failures are Excel's `#NUM!`, the resource failures
/// stay refusals — `RATE`'s seam, verbatim.
fn solvedRate(outcome: solve.Error!f64) FnError!Value {
    const r = outcome catch |e| switch (e) {
        error.BadDomain, error.NoConvergence => return Value.err(.num),
        error.LimitExceeded => return error.LimitExceeded,
        error.Cancelled => return error.Cancelled,
    };
    return arith(r);
}

fn fnIrr(ctx: CallCtx, args: []const Value) FnError!Value {
    // §5.3c by hand (the collection-first shape): the fold reads
    // before the guess slot.
    const flows = switch (try collectNumbers(ctx, args[0..1])) {
        .failed => |f| return .{ .scalar = f },
        .nums => |n| n,
    };
    if (scalarSlotError(args, 1)) |e| return .{ .scalar = e };
    const guess = optNum(args, 1, 0.1);
    if (!mixedSigns(flows)) return Value.err(.num);
    const residual: IrrResidual = .{ .flows = flows };
    return solvedRate(solve.newton(&residual, IrrResidual.eval, guess, -1.0, ctx.work()));
}

/// XNPV/XIRR's validated schedule: flows and dates folded per §5.3c,
/// dates truncated and domain-checked under the ACTIVE epoch, every
/// date on or after the first. The times are 365-day years from that
/// first date — the pair's documented day count, epoch-invariant once
/// the serials themselves are legal.
const Schedule = struct {
    flows: []const f64,
    times: []const f64,
};

const ScheduleResult = union(enum) {
    ok: Schedule,
    failed: value.ScalarValue,
};

fn xSchedule(ctx: CallCtx, args: []const Value, flows_at: usize) FnError!ScheduleResult {
    const flows = switch (try collectNumbers(ctx, args[flows_at .. flows_at + 1])) {
        .failed => |f| return .{ .failed = f },
        .nums => |n| n,
    };
    const dates = switch (try collectNumbers(ctx, args[flows_at + 1 .. flows_at + 2])) {
        .failed => |f| return .{ .failed = f },
        .nums => |n| n,
    };
    // Pairing is positional AFTER each side folded, so the counts must
    // agree — and zero pairs leave the day count nothing to anchor at.
    // Both are Excel's #NUM!.
    if (flows.len != dates.len or flows.len == 0) {
        return .{ .failed = value.ScalarValue.errorOf(.num) };
    }
    const d0 = wholeSerial(ctx, dates[0]) orelse
        return .{ .failed = value.ScalarValue.errorOf(.num) };
    const times = try ctx.arena().alloc(f64, dates.len);
    for (dates, times) |d, *t| {
        const dd = wholeSerial(ctx, d) orelse
            return .{ .failed = value.ScalarValue.errorOf(.num) };
        if (dd < d0) return .{ .failed = value.ScalarValue.errorOf(.num) };
        t.* = @as(f64, @floatFromInt(dd - d0)) / 365.0;
    }
    return .{ .ok = .{ .flows = flows, .times = times } };
}

fn fnXnpv(ctx: CallCtx, args: []const Value) FnError!Value {
    const rate = numArg(args, 0);
    const sched = switch (try xSchedule(ctx, args, 1)) {
        .failed => |f| return .{ .scalar = f },
        .ok => |s| s,
    };
    // 1 + rate ≤ 0 needs no gate: log1p answers −inf or NaN, the terms
    // go non-finite, and N4a's #NUM! is the domain statement.
    const lr = std.math.log1p(rate);
    var total: f64 = 0;
    for (sched.flows, sched.times) |v, t| {
        total += v * @exp(-t * lr);
    }
    return arith(total);
}

/// XIRR's residual — XNPV at r over the validated schedule, and its
/// derivative. The same exponential spelling as the evaluation path,
/// so the root the solver finds is a root of the function XNPV
/// actually computes.
const XirrResidual = struct {
    sched: Schedule,

    fn eval(self: *const XirrResidual, r: f64) solve.Fdf {
        const lr = std.math.log1p(r);
        var f: f64 = 0;
        var df: f64 = 0;
        for (self.sched.flows, self.sched.times) |v, t| {
            const term = v * @exp(-t * lr);
            f += term;
            df -= t * term / (1 + r);
        }
        return .{ .f = f, .df = df };
    }
};

fn fnXirr(ctx: CallCtx, args: []const Value) FnError!Value {
    const sched = switch (try xSchedule(ctx, args, 0)) {
        .failed => |f| return .{ .scalar = f },
        .ok => |s| s,
    };
    if (scalarSlotError(args, 2)) |e| return .{ .scalar = e };
    const guess = optNum(args, 2, 0.1);
    if (!mixedSigns(sched.flows)) return Value.err(.num);
    const residual: XirrResidual = .{ .sched = sched };
    return solvedRate(solve.newton(&residual, XirrResidual.eval, guess, -1.0, ctx.work()));
}

fn fnSln(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const cost = numArg(args, 0);
    const salvage = numArg(args, 1);
    const life = numArg(args, 2);
    if (life == 0) return Value.err(.div0);
    return arith((cost - salvage) / life);
}

fn fnSyd(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const cost = numArg(args, 0);
    const salvage = numArg(args, 1);
    const life = numArg(args, 2);
    const per = numArg(args, 3);
    if (per < 1 or per > life) return Value.err(.num);
    // per ∈ [1, life] forces life ≥ 1, so the denominator is at least
    // 2 — the bounds check is why SYD has no #DIV/0! plane.
    return arith((cost - salvage) * (life - per + 1) * 2 / (life * (life + 1)));
}

fn fnDb(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const cost = numArg(args, 0);
    const salvage = numArg(args, 1);
    // DB's schedule is discrete — whole years around one partial first
    // year — so its three counters truncate; DDB below stays
    // continuous because its cap algebra never needs the calendar.
    const life = @trunc(numArg(args, 2));
    const per = @trunc(numArg(args, 3));
    const month = @trunc(optNum(args, 4, 12));
    if (month < 1 or month > 12) return Value.err(.num);
    // A partial first year opens a trailing stub: period life+1 exists
    // exactly when month < 12.
    const last: f64 = if (month == 12) life else life + 1;
    if (per < 1 or per > last) return Value.err(.num);
    if (cost == 0) return Value.err(.div0);
    if (life == 0) return Value.err(.div0);
    // The rate rounded to three decimals is Excel's own text, not a
    // choice — the rounding is why DB and DDB disagree on the same
    // schedule.
    const rate = @round((1 - std.math.pow(f64, salvage / cost, 1 / life)) * 1000) / 1000;
    const first = cost * rate * month / 12;
    if (per == 1) return arith(first);
    const book = cost - first;
    if (per <= life) return arith(book * rate * std.math.pow(f64, 1 - rate, per - 2));
    return arith(book * std.math.pow(f64, 1 - rate, life - 1) * rate * (12 - month) / 12);
}

fn fnDdb(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const cost = numArg(args, 0);
    const salvage = numArg(args, 1);
    const life = numArg(args, 2);
    const per = numArg(args, 3);
    const factor = optNum(args, 4, 2);
    if (per < 1 or per > life) return Value.err(.num);
    const q = 1 - factor / life;
    // The salvage floor IS the memory of every earlier period's cap:
    // once the uncapped walk crosses salvage, the book value the real
    // schedule carries is salvage itself, and the min/max pair below
    // reproduces the documented per-period rule in closed form —
    // including a first-period factor above life (the whole
    // depreciable base at once, zero ever after).
    const book = @max(cost * std.math.pow(f64, q, per - 1), salvage);
    const dep = @min(book * factor / life, book - salvage);
    return arith(@max(dep, 0));
}

// ─── M9d / F4b engineering: the implementations ──────────────────
//
// The failure planes are M9c1's pin applied to a batch that never
// divides by a caller's value: there is no spelled-out denominator
// anywhere in F4b, so the batch has no `#DIV/0!` plane — its planes
// are the doc pages' own. `CONVERT` answers `#N/A` three ways (a unit
// that does not exist, a binary prefix off the information group, a
// cross-group pair) because that is Excel's text, not a coercion
// failure. The base-conversion and BIT* names answer `#NUM!` for every
// domain violation the docs enumerate — an invalid digit, an
// out-of-range value, a non-integer BIT* operand, a shift past 53, a
// result past 2^48 − 1 — and the complex names answer `#NUM!` for text
// that is not in x+yi form. `#VALUE!` appears exactly where the docs
// put it: a nonnumeric argument (the dispatcher's coercion), a suffix
// that is not lowercase `i`/`j`, and a suffix conflict across IMSUM /
// IMPRODUCT arguments. Every other non-finite is N4a's `#NUM!` — a
// CONVERT overflow and an IM* overflow refuse themselves through
// `arith`/`formatComplex`, never through a gate the arithmetic did
// not ask for.

/// CONVERT's measurement groups. Same group or `#N/A` — temperature is
/// a group like any other, but converts affinely rather than linearly.
const UnitGroup = enum {
    mass,
    distance,
    time,
    pressure,
    force,
    energy,
    power,
    magnetism,
    temperature,
    volume,
    area,
    information,
    speed,
};

const TempKind = enum { none, celsius, fahrenheit, kelvin, rankine, reaumur };

/// One row of the doc page's unit tables. `factor` converts to the
/// group's base unit (g, m, s, Pa, N, J, W, T, m³, m², bit, m/s);
/// temperature rows carry 1 and read `temp` instead.
const Unit = struct {
    name: []const u8,
    group: UnitGroup,
    factor: f64,
    /// The doc's asterisk: a metric prefix may attach. Case-sensitive,
    /// like the unit names themselves.
    metric: bool = false,
    /// A squared or cubed metric unit raises an attached prefix with
    /// it — a square kilometer is (1000 m)², not 1000 m².
    power: u8 = 1,
    temp: TempKind = .none,
};

// The exact constants the doc's own examples pin: the international
// pound and foot, the US gallon, the IT calorie/BTU, the mechanical
// horsepower. Derived units are written as the products they are, so
// the identities (a slug is lbf·s²/ft, a psi is lbf/in²) hold to the
// bit.
const lbf_newton = 4.4482216152605;
const gal_m3 = 3.785411784e-3;
const uk_gal_m3 = 4.54609e-3;
const ly_meter = 9.4607304725808e15;
const picapt_meter = 0.0254 / 72.0;
const survey_mile_meter = 6336000.0 / 3937.0;
const hp_watt = 745.69987158227022;

const units = [_]Unit{
    // ── weight and mass, base gram ──
    .{ .name = "g", .group = .mass, .factor = 1, .metric = true },
    .{ .name = "sg", .group = .mass, .factor = 1000.0 * lbf_newton / 0.3048 },
    .{ .name = "lbm", .group = .mass, .factor = 453.59237 },
    // CODATA-86, the interop constant Excel's ATP era froze.
    .{ .name = "u", .group = .mass, .factor = 1.6605402e-24, .metric = true },
    .{ .name = "ozm", .group = .mass, .factor = 28.349523125 },
    .{ .name = "grain", .group = .mass, .factor = 0.06479891 },
    .{ .name = "cwt", .group = .mass, .factor = 45359.237 },
    .{ .name = "shweight", .group = .mass, .factor = 45359.237 },
    .{ .name = "uk_cwt", .group = .mass, .factor = 50802.34544 },
    .{ .name = "lcwt", .group = .mass, .factor = 50802.34544 },
    .{ .name = "hweight", .group = .mass, .factor = 50802.34544 },
    .{ .name = "stone", .group = .mass, .factor = 6350.29318 },
    .{ .name = "ton", .group = .mass, .factor = 907184.74 },
    .{ .name = "uk_ton", .group = .mass, .factor = 1016046.9088 },
    .{ .name = "LTON", .group = .mass, .factor = 1016046.9088 },
    .{ .name = "brton", .group = .mass, .factor = 1016046.9088 },

    // ── distance, base meter ──
    .{ .name = "m", .group = .distance, .factor = 1, .metric = true },
    .{ .name = "mi", .group = .distance, .factor = 1609.344 },
    .{ .name = "Nmi", .group = .distance, .factor = 1852 },
    .{ .name = "in", .group = .distance, .factor = 0.0254 },
    .{ .name = "ft", .group = .distance, .factor = 0.3048 },
    .{ .name = "yd", .group = .distance, .factor = 0.9144 },
    .{ .name = "ang", .group = .distance, .factor = 1e-10, .metric = true },
    .{ .name = "ell", .group = .distance, .factor = 1.143 },
    .{ .name = "ly", .group = .distance, .factor = ly_meter },
    .{ .name = "parsec", .group = .distance, .factor = 3.08567758128155e16 },
    .{ .name = "pc", .group = .distance, .factor = 3.08567758128155e16 },
    .{ .name = "Picapt", .group = .distance, .factor = picapt_meter },
    .{ .name = "Pica", .group = .distance, .factor = picapt_meter },
    .{ .name = "pica", .group = .distance, .factor = 0.0254 / 6.0 },
    .{ .name = "survey_mi", .group = .distance, .factor = survey_mile_meter },

    // ── time, base second ──
    .{ .name = "yr", .group = .time, .factor = 31557600 },
    .{ .name = "day", .group = .time, .factor = 86400 },
    .{ .name = "d", .group = .time, .factor = 86400 },
    .{ .name = "hr", .group = .time, .factor = 3600 },
    .{ .name = "mn", .group = .time, .factor = 60 },
    .{ .name = "min", .group = .time, .factor = 60 },
    .{ .name = "sec", .group = .time, .factor = 1, .metric = true },
    .{ .name = "s", .group = .time, .factor = 1, .metric = true },

    // ── pressure, base pascal ──
    .{ .name = "Pa", .group = .pressure, .factor = 1, .metric = true },
    .{ .name = "p", .group = .pressure, .factor = 1, .metric = true },
    .{ .name = "atm", .group = .pressure, .factor = 101325, .metric = true },
    .{ .name = "at", .group = .pressure, .factor = 101325, .metric = true },
    .{ .name = "mmHg", .group = .pressure, .factor = 101325.0 / 760.0, .metric = true },
    .{ .name = "psi", .group = .pressure, .factor = lbf_newton / 0.00064516 },
    .{ .name = "Torr", .group = .pressure, .factor = 101325.0 / 760.0 },

    // ── force, base newton ──
    .{ .name = "N", .group = .force, .factor = 1, .metric = true },
    .{ .name = "dyn", .group = .force, .factor = 1e-5, .metric = true },
    .{ .name = "dy", .group = .force, .factor = 1e-5, .metric = true },
    .{ .name = "lbf", .group = .force, .factor = lbf_newton },

    // ── energy, base joule ──
    .{ .name = "J", .group = .energy, .factor = 1, .metric = true },
    .{ .name = "e", .group = .energy, .factor = 1e-7, .metric = true },
    .{ .name = "c", .group = .energy, .factor = 4.184, .metric = true },
    .{ .name = "cal", .group = .energy, .factor = 4.1868, .metric = true },
    .{ .name = "eV", .group = .energy, .factor = 1.602176462e-19, .metric = true },
    .{ .name = "ev", .group = .energy, .factor = 1.602176462e-19, .metric = true },
    .{ .name = "HPh", .group = .energy, .factor = hp_watt * 3600.0 },
    .{ .name = "hh", .group = .energy, .factor = hp_watt * 3600.0 },
    .{ .name = "Wh", .group = .energy, .factor = 3600, .metric = true },
    .{ .name = "wh", .group = .energy, .factor = 3600, .metric = true },
    .{ .name = "flb", .group = .energy, .factor = lbf_newton * 0.3048 },
    .{ .name = "BTU", .group = .energy, .factor = 1055.05585262 },
    .{ .name = "btu", .group = .energy, .factor = 1055.05585262 },

    // ── power, base watt ──
    .{ .name = "HP", .group = .power, .factor = hp_watt },
    .{ .name = "h", .group = .power, .factor = hp_watt },
    .{ .name = "PS", .group = .power, .factor = 735.49875 },
    .{ .name = "W", .group = .power, .factor = 1, .metric = true },
    .{ .name = "w", .group = .power, .factor = 1, .metric = true },

    // ── magnetism, base tesla ──
    .{ .name = "T", .group = .magnetism, .factor = 1, .metric = true },
    .{ .name = "ga", .group = .magnetism, .factor = 1e-4, .metric = true },

    // ── temperature — affine, so `factor` is unread ──
    .{ .name = "C", .group = .temperature, .factor = 1, .temp = .celsius },
    .{ .name = "cel", .group = .temperature, .factor = 1, .temp = .celsius },
    .{ .name = "F", .group = .temperature, .factor = 1, .temp = .fahrenheit },
    .{ .name = "fah", .group = .temperature, .factor = 1, .temp = .fahrenheit },
    .{ .name = "K", .group = .temperature, .factor = 1, .metric = true, .temp = .kelvin },
    .{ .name = "kel", .group = .temperature, .factor = 1, .metric = true, .temp = .kelvin },
    .{ .name = "Rank", .group = .temperature, .factor = 1, .temp = .rankine },
    .{ .name = "Reau", .group = .temperature, .factor = 1, .temp = .reaumur },

    // ── volume, base cubic meter ──
    .{ .name = "tsp", .group = .volume, .factor = gal_m3 / 768.0 },
    .{ .name = "tspm", .group = .volume, .factor = 5e-6 },
    .{ .name = "tbs", .group = .volume, .factor = gal_m3 / 256.0 },
    .{ .name = "oz", .group = .volume, .factor = gal_m3 / 128.0 },
    .{ .name = "cup", .group = .volume, .factor = gal_m3 / 16.0 },
    .{ .name = "pt", .group = .volume, .factor = gal_m3 / 8.0 },
    .{ .name = "us_pt", .group = .volume, .factor = gal_m3 / 8.0 },
    .{ .name = "uk_pt", .group = .volume, .factor = uk_gal_m3 / 8.0 },
    .{ .name = "qt", .group = .volume, .factor = gal_m3 / 4.0 },
    .{ .name = "uk_qt", .group = .volume, .factor = uk_gal_m3 / 4.0 },
    .{ .name = "gal", .group = .volume, .factor = gal_m3 },
    .{ .name = "uk_gal", .group = .volume, .factor = uk_gal_m3 },
    .{ .name = "l", .group = .volume, .factor = 1e-3, .metric = true },
    .{ .name = "L", .group = .volume, .factor = 1e-3, .metric = true },
    .{ .name = "lt", .group = .volume, .factor = 1e-3, .metric = true },
    .{ .name = "ang3", .group = .volume, .factor = 1e-30, .metric = true, .power = 3 },
    .{ .name = "ang^3", .group = .volume, .factor = 1e-30, .metric = true, .power = 3 },
    .{ .name = "barrel", .group = .volume, .factor = gal_m3 * 42.0 },
    .{ .name = "bushel", .group = .volume, .factor = 2150.42 * 1.6387064e-5 },
    .{ .name = "ft3", .group = .volume, .factor = 0.028316846592 },
    .{ .name = "ft^3", .group = .volume, .factor = 0.028316846592 },
    .{ .name = "in3", .group = .volume, .factor = 1.6387064e-5 },
    .{ .name = "in^3", .group = .volume, .factor = 1.6387064e-5 },
    .{ .name = "ly3", .group = .volume, .factor = ly_meter * ly_meter * ly_meter },
    .{ .name = "ly^3", .group = .volume, .factor = ly_meter * ly_meter * ly_meter },
    .{ .name = "m3", .group = .volume, .factor = 1, .metric = true, .power = 3 },
    .{ .name = "m^3", .group = .volume, .factor = 1, .metric = true, .power = 3 },
    .{ .name = "mi3", .group = .volume, .factor = 1609.344 * 1609.344 * 1609.344 },
    .{ .name = "mi^3", .group = .volume, .factor = 1609.344 * 1609.344 * 1609.344 },
    .{ .name = "yd3", .group = .volume, .factor = 0.764554857984 },
    .{ .name = "yd^3", .group = .volume, .factor = 0.764554857984 },
    .{ .name = "Nmi3", .group = .volume, .factor = 1852.0 * 1852.0 * 1852.0 },
    .{ .name = "Nmi^3", .group = .volume, .factor = 1852.0 * 1852.0 * 1852.0 },
    .{ .name = "Picapt3", .group = .volume, .factor = picapt_meter * picapt_meter * picapt_meter },
    .{ .name = "Picapt^3", .group = .volume, .factor = picapt_meter * picapt_meter * picapt_meter },
    .{ .name = "Pica3", .group = .volume, .factor = picapt_meter * picapt_meter * picapt_meter },
    .{ .name = "Pica^3", .group = .volume, .factor = picapt_meter * picapt_meter * picapt_meter },
    .{ .name = "GRT", .group = .volume, .factor = 2.8316846592 },
    .{ .name = "regton", .group = .volume, .factor = 2.8316846592 },
    .{ .name = "MTON", .group = .volume, .factor = 1.13267386368 },

    // ── area, base square meter ──
    .{ .name = "uk_acre", .group = .area, .factor = 4046.8564224 },
    .{ .name = "us_acre", .group = .area, .factor = 4046.87260987425 },
    .{ .name = "ang2", .group = .area, .factor = 1e-20, .metric = true, .power = 2 },
    .{ .name = "ang^2", .group = .area, .factor = 1e-20, .metric = true, .power = 2 },
    .{ .name = "ar", .group = .area, .factor = 100, .metric = true },
    .{ .name = "ft2", .group = .area, .factor = 0.09290304 },
    .{ .name = "ft^2", .group = .area, .factor = 0.09290304 },
    .{ .name = "ha", .group = .area, .factor = 1e4 },
    .{ .name = "in2", .group = .area, .factor = 6.4516e-4 },
    .{ .name = "in^2", .group = .area, .factor = 6.4516e-4 },
    .{ .name = "ly2", .group = .area, .factor = ly_meter * ly_meter },
    .{ .name = "ly^2", .group = .area, .factor = ly_meter * ly_meter },
    .{ .name = "m2", .group = .area, .factor = 1, .metric = true, .power = 2 },
    .{ .name = "m^2", .group = .area, .factor = 1, .metric = true, .power = 2 },
    .{ .name = "Morgen", .group = .area, .factor = 2500 },
    .{ .name = "mi2", .group = .area, .factor = 1609.344 * 1609.344 },
    .{ .name = "mi^2", .group = .area, .factor = 1609.344 * 1609.344 },
    .{ .name = "Nmi2", .group = .area, .factor = 1852.0 * 1852.0 },
    .{ .name = "Nmi^2", .group = .area, .factor = 1852.0 * 1852.0 },
    .{ .name = "Picapt2", .group = .area, .factor = picapt_meter * picapt_meter },
    .{ .name = "Picapt^2", .group = .area, .factor = picapt_meter * picapt_meter },
    .{ .name = "Pica2", .group = .area, .factor = picapt_meter * picapt_meter },
    .{ .name = "Pica^2", .group = .area, .factor = picapt_meter * picapt_meter },
    .{ .name = "yd2", .group = .area, .factor = 0.83612736 },
    .{ .name = "yd^2", .group = .area, .factor = 0.83612736 },

    // ── information, base bit — the one group binary prefixes reach ──
    .{ .name = "bit", .group = .information, .factor = 1, .metric = true },
    .{ .name = "byte", .group = .information, .factor = 8, .metric = true },

    // ── speed, base meters per second ──
    .{ .name = "admkn", .group = .speed, .factor = 1853.184 / 3600.0 },
    .{ .name = "kn", .group = .speed, .factor = 1852.0 / 3600.0 },
    .{ .name = "m/h", .group = .speed, .factor = 1.0 / 3600.0, .metric = true },
    .{ .name = "m/hr", .group = .speed, .factor = 1.0 / 3600.0, .metric = true },
    .{ .name = "m/s", .group = .speed, .factor = 1, .metric = true },
    .{ .name = "m/sec", .group = .speed, .factor = 1, .metric = true },
    .{ .name = "mph", .group = .speed, .factor = 1609.344 / 3600.0 },
};

const UnitPrefix = struct {
    name: []const u8,
    factor: f64,
    /// Binary prefixes attach to the information group ONLY — the
    /// doc's own `#N/A` for every other unit.
    binary: bool = false,
};

const unit_prefixes = [_]UnitPrefix{
    .{ .name = "Yi", .factor = @floatFromInt(@as(u128, 1) << 80), .binary = true },
    .{ .name = "Zi", .factor = @floatFromInt(@as(u128, 1) << 70), .binary = true },
    .{ .name = "Ei", .factor = @floatFromInt(@as(u128, 1) << 60), .binary = true },
    .{ .name = "Pi", .factor = @floatFromInt(@as(u128, 1) << 50), .binary = true },
    .{ .name = "Ti", .factor = @floatFromInt(@as(u128, 1) << 40), .binary = true },
    .{ .name = "Gi", .factor = @floatFromInt(@as(u128, 1) << 30), .binary = true },
    .{ .name = "Mi", .factor = @floatFromInt(@as(u128, 1) << 20), .binary = true },
    .{ .name = "ki", .factor = 1024, .binary = true },
    .{ .name = "Y", .factor = 1e24 },
    .{ .name = "Z", .factor = 1e21 },
    .{ .name = "E", .factor = 1e18 },
    .{ .name = "P", .factor = 1e15 },
    .{ .name = "T", .factor = 1e12 },
    .{ .name = "G", .factor = 1e9 },
    .{ .name = "M", .factor = 1e6 },
    .{ .name = "k", .factor = 1e3 },
    .{ .name = "h", .factor = 1e2 },
    // The doc spells dekao both ways.
    .{ .name = "da", .factor = 1e1 },
    .{ .name = "e", .factor = 1e1 },
    .{ .name = "d", .factor = 1e-1 },
    .{ .name = "c", .factor = 1e-2 },
    .{ .name = "m", .factor = 1e-3 },
    .{ .name = "u", .factor = 1e-6 },
    .{ .name = "n", .factor = 1e-9 },
    .{ .name = "p", .factor = 1e-12 },
    .{ .name = "f", .factor = 1e-15 },
    .{ .name = "a", .factor = 1e-18 },
    .{ .name = "z", .factor = 1e-21 },
    .{ .name = "y", .factor = 1e-24 },
};

const ResolvedUnit = struct {
    unit: *const Unit,
    /// The prefix's contribution, already raised for a squared or
    /// cubed unit. 1 when no prefix attached.
    scale: f64,
};

/// The doc's case-sensitive two-step read of a unit string: an exact
/// unit name first — `min` is the minute, never milli-`in`, and `e` is
/// the erg, never a bare dekao — then every prefix whose remainder is
/// a prefix-capable unit. No fold, no trim: `KG` is `#N/A`.
fn resolveUnit(s: []const u8) ?ResolvedUnit {
    for (&units) |*u| {
        if (std.mem.eql(u8, u.name, s)) return .{ .unit = u, .scale = 1 };
    }
    for (&unit_prefixes) |*p| {
        if (s.len <= p.name.len) continue;
        if (!std.mem.startsWith(u8, s, p.name)) continue;
        for (&units) |*u| {
            if (!std.mem.eql(u8, u.name, s[p.name.len..])) continue;
            if (!u.metric) continue;
            if (p.binary and u.group != .information) continue;
            var scale: f64 = p.factor;
            var k: u8 = 1;
            while (k < u.power) : (k += 1) scale *= p.factor;
            return .{ .unit = u, .scale = scale };
        }
    }
    return null;
}

fn tempToKelvin(r: ResolvedUnit, x: f64) f64 {
    return switch (r.unit.temp) {
        .none => unreachable,
        .celsius => x + 273.15,
        .fahrenheit => (x + 459.67) / 1.8,
        // Kelvin is the group's one absolute scale, which is why it is
        // the one temperature a prefix can attach to.
        .kelvin => x * r.scale,
        .rankine => x / 1.8,
        .reaumur => x * 1.25 + 273.15,
    };
}

fn tempFromKelvin(r: ResolvedUnit, k: f64) f64 {
    return switch (r.unit.temp) {
        .none => unreachable,
        .celsius => k - 273.15,
        .fahrenheit => k * 1.8 - 459.67,
        .kelvin => k / r.scale,
        .rankine => k * 1.8,
        .reaumur => (k - 273.15) * 0.8,
    };
}

fn fnConvert(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const x = numArg(args, 0);
    const from = resolveUnit(textArg(args, 1)) orelse return Value.err(.na);
    const to = resolveUnit(textArg(args, 2)) orelse return Value.err(.na);
    if (from.unit.group != to.unit.group) return Value.err(.na);
    if (from.unit.group == .temperature) {
        return arith(tempFromKelvin(to, tempToKelvin(from, x)));
    }
    // Factors are compile-time constants and never zero, so the one
    // division here is not a plane. An overflowing conversion (cubic
    // light-years into cubic angstroms) goes non-finite and refuses
    // through `arith` — N4a, no gate.
    return arith(x * (from.unit.factor * from.scale) / (to.unit.factor * to.scale));
}

fn fnDelta(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return arith(if (numArg(args, 0) == optNum(args, 1, 0)) 1 else 0);
}

fn fnGestep(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return arith(if (numArg(args, 0) >= optNum(args, 1, 0)) 1 else 0);
}

// ─── the base-conversion six: one ten-character window ───────────

/// The field width behind each base's ten-character limit: 40 bits
/// hex, 30 octal, 10 binary. The top bit of the FULL field is the
/// sign — a shorter string can never reach it, so two's complement
/// applies exactly to ten-character inputs.
fn baseFieldBits(base: u8) u6 {
    return switch (base) {
        2 => 10,
        8 => 30,
        16 => 40,
        else => unreachable,
    };
}

fn digitVal(c: u8, base: u8) ?u8 {
    // Hex digits fold; unit names and complex suffixes do not. The
    // asymmetry is Excel's: `HEX2DEC("a5")` is 165, `CONVERT(1,"KG",…)`
    // is `#N/A`.
    const d: u8 = switch (c) {
        '0'...'9' => c - '0',
        'a'...'f' => c - 'a' + 10,
        'A'...'F' => c - 'A' + 10,
        else => return null,
    };
    return if (d < base) d else null;
}

fn baseParse(s: []const u8, base: u8) ?i64 {
    if (s.len == 0 or s.len > 10) return null;
    var v: u64 = 0;
    for (s) |c| {
        const d = digitVal(c, base) orelse return null;
        v = v * base + d;
    }
    const bits = baseFieldBits(base);
    const half = @as(u64, 1) << (bits - 1);
    if (v >= half) return @as(i64, @intCast(v)) - (@as(i64, 1) << bits);
    return @intCast(v);
}

fn fromBase(args: []const Value, base: u8) Value {
    const n = baseParse(textArg(args, 0), base) orelse return Value.err(.num);
    return arith(@floatFromInt(n));
}

fn fnBin2Dec(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return fromBase(args, 2);
}

fn fnOct2Dec(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return fromBase(args, 8);
}

fn fnHex2Dec(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return fromBase(args, 16);
}

fn textValue(ctx: CallCtx, s: []const u8) FnError!Value {
    return .{ .scalar = .{ .text = try ctx.arena().dupe(u8, s) } };
}

fn toBase(ctx: CallCtx, args: []const Value, base: u8) FnError!Value {
    const bits = baseFieldBits(base);
    const digit_chars = "0123456789ABCDEF";
    const b: u64 = base;
    const half: f64 = @floatFromInt(@as(u64, 1) << (bits - 1));
    // Number and places both truncate toward zero — the doc's own
    // line — and the bounds read the truncated value.
    const t = @trunc(numArg(args, 0));
    if (t < -half or t > half - 1) return Value.err(.num);
    var buf: [10]u8 = undefined;
    if (t < 0) {
        // The full ten-character two's complement; places is ignored,
        // per Excel's own text.
        var v: u64 = @intCast((@as(i64, 1) << bits) + @as(i64, @intFromFloat(t)));
        var k: usize = 10;
        while (k > 0) {
            k -= 1;
            buf[k] = digit_chars[@intCast(v % b)];
            v /= b;
        }
        assert(v == 0);
        return textValue(ctx, buf[0..10]);
    }
    var v: u64 = @intFromFloat(t);
    var k: usize = 10;
    while (true) {
        k -= 1;
        buf[k] = digit_chars[@intCast(v % b)];
        v /= b;
        if (v == 0) break;
    }
    if (args.len > 1) {
        // The output field is ten characters by definition, so places
        // lives in [1, 10] — and a result wider than places is the
        // doc's own #NUM!.
        const p = @trunc(numArg(args, 1));
        if (p < 1 or p > 10) return Value.err(.num);
        const places: usize = @intFromFloat(p);
        if (places < 10 - k) return Value.err(.num);
        const start = 10 - places;
        @memset(buf[start..k], '0');
        return textValue(ctx, buf[start..]);
    }
    return textValue(ctx, buf[k..]);
}

fn fnDec2Bin(ctx: CallCtx, args: []const Value) FnError!Value {
    return toBase(ctx, args, 2);
}

fn fnDec2Oct(ctx: CallCtx, args: []const Value) FnError!Value {
    return toBase(ctx, args, 8);
}

fn fnDec2Hex(ctx: CallCtx, args: []const Value) FnError!Value {
    return toBase(ctx, args, 16);
}

// ─── the BIT* five: 48-bit nonnegative integers ──────────────────

const bit_field_max: u64 = (1 << 48) - 1;

/// A BIT* operand — a nonnegative integer below 2^48 — or the
/// family's documented `#NUM!` for a negative, fractional, or
/// oversized one. Nonnumeric arguments never reach here: the
/// dispatcher's `.number` coercion is the doc's `#VALUE!`.
fn bitOperand(x: f64) ?u64 {
    if (x < 0 or x > @as(f64, @floatFromInt(bit_field_max)) or x != @trunc(x)) return null;
    return @intFromFloat(x);
}

fn fnBitand(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const a = bitOperand(numArg(args, 0)) orelse return Value.err(.num);
    const b = bitOperand(numArg(args, 1)) orelse return Value.err(.num);
    return arith(@floatFromInt(a & b));
}

fn fnBitor(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const a = bitOperand(numArg(args, 0)) orelse return Value.err(.num);
    const b = bitOperand(numArg(args, 1)) orelse return Value.err(.num);
    return arith(@floatFromInt(a | b));
}

fn fnBitxor(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const a = bitOperand(numArg(args, 0)) orelse return Value.err(.num);
    const b = bitOperand(numArg(args, 1)) orelse return Value.err(.num);
    return arith(@floatFromInt(a ^ b));
}

/// Both shift names in one arithmetic: BITRSHIFT(n, s) IS
/// BITLSHIFT(n, −s), documented on both pages. The magnitude bound
/// reads the CALLER's argument — |shift| > 53 refuses before the sign
/// flips — a fractional shift violates the same integer constraint the
/// operands carry, and a left shift past 2^48 − 1 is the doc's own
/// `#NUM!` rather than a wrap.
fn bitShifted(args: []const Value, sign: f64) Value {
    const n = bitOperand(numArg(args, 0)) orelse return Value.err(.num);
    const raw = numArg(args, 1);
    if (raw != @trunc(raw) or @abs(raw) > 53) return Value.err(.num);
    const s = raw * sign;
    if (s >= 0) {
        const sh: u6 = @intFromFloat(s);
        if (n > bit_field_max >> sh) return Value.err(.num);
        return arith(@floatFromInt(n << sh));
    }
    const sh: u6 = @intFromFloat(-s);
    return arith(@floatFromInt(n >> sh));
}

fn fnBitlshift(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return bitShifted(args, 1);
}

fn fnBitrshift(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    return bitShifted(args, -1);
}

// ─── the complex six: one parse, one format ──────────────────────

/// A parsed inumber. `suffix` is `i`, `j`, or 0 for a pure real whose
/// text never named one — the three-valued field is what lets IMSUM
/// and IMPRODUCT hold "the arguments must agree" without inventing an
/// agreement for arguments that never spoke.
const ComplexVal = struct {
    re: f64,
    im: f64,
    suffix: u8,
};

/// Scan one signed coefficient at `at`: sign, digits with an optional
/// point, an optional exponent. The exponent is taken greedily —
/// `3e+4i` is 30000·i, because a bare `3e` is not a number the other
/// reading could keep. No spaces, no locale, no thousands separators:
/// the grammar is the one `COMPLEX` itself writes.
fn scanCoefficient(s: []const u8, at: usize) ?struct { v: f64, end: usize } {
    var i = at;
    if (i < s.len and (s[i] == '+' or s[i] == '-')) i += 1;
    var digits = false;
    while (i < s.len and std.ascii.isDigit(s[i])) : (i += 1) digits = true;
    if (i < s.len and s[i] == '.') {
        i += 1;
        while (i < s.len and std.ascii.isDigit(s[i])) : (i += 1) digits = true;
    }
    if (!digits) return null;
    if (i < s.len and (s[i] == 'e' or s[i] == 'E')) {
        var j = i + 1;
        if (j < s.len and (s[j] == '+' or s[j] == '-')) j += 1;
        var exp_digits = false;
        while (j < s.len and std.ascii.isDigit(s[j])) : (j += 1) exp_digits = true;
        if (exp_digits) i = j;
    }
    const v = std.fmt.parseFloat(f64, s[at..i]) catch return null;
    if (!std.math.isFinite(v)) return null;
    return .{ .v = v, .end = i };
}

fn complexSuffix(c: u8) bool {
    // Lowercase only — the doc's own #VALUE! covers `I` and `J`, and
    // the parse's #NUM! covers them here.
    return c == 'i' or c == 'j';
}

/// The x+yi grammar, exactly: a real, an imaginary with an optional
/// coefficient, or both with the second term signed. Anything else —
/// spaces included — is the doc's `#NUM!`.
fn parseComplex(s: []const u8) ?ComplexVal {
    if (s.len == 0) return null;
    // A bare or signed suffix: `i`, `-i`, `+j`.
    {
        var i: usize = 0;
        var sign: f64 = 1;
        if (s[0] == '+' or s[0] == '-') {
            if (s[0] == '-') sign = -1;
            i = 1;
        }
        if (i + 1 == s.len and complexSuffix(s[i])) {
            return .{ .re = 0, .im = sign, .suffix = s[i] };
        }
    }
    const first = scanCoefficient(s, 0) orelse return null;
    if (first.end == s.len) return .{ .re = first.v, .im = 0, .suffix = 0 };
    // `<n>i` — a coefficient wearing the suffix directly.
    if (first.end + 1 == s.len and complexSuffix(s[first.end])) {
        return .{ .re = 0, .im = first.v, .suffix = s[first.end] };
    }
    // Both terms: the separator IS the second coefficient's sign, so
    // the second scan re-reads it.
    if (s[first.end] != '+' and s[first.end] != '-') return null;
    if (first.end + 2 == s.len and complexSuffix(s[first.end + 1])) {
        const im: f64 = if (s[first.end] == '-') -1 else 1;
        return .{ .re = first.v, .im = im, .suffix = s[first.end + 1] };
    }
    const second = scanCoefficient(s, first.end) orelse return null;
    if (second.end + 1 != s.len) return null;
    if (!complexSuffix(s[second.end])) return null;
    return .{ .re = first.v, .im = second.v, .suffix = s[second.end] };
}

/// Excel's complex text: coefficients through `formatNumber` — the
/// same general format every other text seam uses — a unit imaginary
/// written bare (`i`, `-i`), a zero imaginary dropped, a zero real
/// with a nonzero imaginary left implicit. A non-finite coefficient is
/// N4a's `#NUM!` before any byte is written.
fn formatComplex(ctx: CallCtx, re: f64, im: f64, suffix: u8) FnError!Value {
    assert(complexSuffix(suffix));
    if (!std.math.isFinite(re) or !std.math.isFinite(im)) return Value.err(.num);
    var buf: [value.format_buf_len]u8 = undefined;
    var out: std.ArrayListUnmanaged(u8) = .empty;
    if (im == 0) {
        try out.appendSlice(ctx.arena(), value.formatNumber(&buf, re));
        return .{ .scalar = .{ .text = out.items } };
    }
    if (re != 0) try out.appendSlice(ctx.arena(), value.formatNumber(&buf, re));
    if (im == 1) {
        if (re != 0) try out.append(ctx.arena(), '+');
    } else if (im == -1) {
        try out.append(ctx.arena(), '-');
    } else {
        const im_text = value.formatNumber(&buf, im);
        if (re != 0 and im_text[0] != '-') try out.append(ctx.arena(), '+');
        try out.appendSlice(ctx.arena(), im_text);
    }
    try out.append(ctx.arena(), suffix);
    return .{ .scalar = .{ .text = out.items } };
}

fn fnComplex(ctx: CallCtx, args: []const Value) FnError!Value {
    const re = numArg(args, 0);
    const im = numArg(args, 1);
    var suffix: u8 = 'i';
    if (args.len > 2) {
        // Exactly `i` or `j`, lowercase — the doc's own #VALUE! for
        // anything else, uppercase included. Checked even when the
        // imaginary part is zero and the suffix would never print.
        const s = textArg(args, 2);
        if (s.len != 1 or !complexSuffix(s[0])) return Value.err(.value);
        suffix = s[0];
    }
    return formatComplex(ctx, re, im, suffix);
}

fn fnImreal(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const c = parseComplex(textArg(args, 0)) orelse return Value.err(.num);
    return arith(c.re);
}

fn fnImaginary(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const c = parseComplex(textArg(args, 0)) orelse return Value.err(.num);
    return arith(c.im);
}

fn fnImabs(ctx: CallCtx, args: []const Value) FnError!Value {
    _ = ctx;
    const c = parseComplex(textArg(args, 0)) orelse return Value.err(.num);
    // The doc's own √(x² + y²), spelled: coefficients large enough to
    // overflow the squares refuse through `arith` — arithmetic over
    // intuition, not a hypot the doc never promised.
    return arith(@sqrt(c.re * c.re + c.im * c.im));
}

/// The suffix the arguments agreed on: 0 stays "none seen yet", a
/// conflict is the family's `#VALUE!` — two texts that disagree about
/// the imaginary unit's name are not two numbers in the same notation.
/// (The doc pages are silent on the conflict; the plane is pinned,
/// the parked §8.2 leg arbitrates.)
fn mergeSuffix(seen: u8, c: ComplexVal) ?u8 {
    if (c.suffix == 0) return seen;
    if (seen != 0 and seen != c.suffix) return null;
    return c.suffix;
}

fn fnImsum(ctx: CallCtx, args: []const Value) FnError!Value {
    var re: f64 = 0;
    var im: f64 = 0;
    var suffix: u8 = 0;
    for (args, 0..) |_, k| {
        const c = parseComplex(textArg(args, k)) orelse return Value.err(.num);
        suffix = mergeSuffix(suffix, c) orelse return Value.err(.value);
        re += c.re;
        im += c.im;
    }
    return formatComplex(ctx, re, im, if (suffix == 0) 'i' else suffix);
}

fn fnImproduct(ctx: CallCtx, args: []const Value) FnError!Value {
    var re: f64 = 1;
    var im: f64 = 0;
    var suffix: u8 = 0;
    for (args, 0..) |_, k| {
        const c = parseComplex(textArg(args, k)) orelse return Value.err(.num);
        suffix = mergeSuffix(suffix, c) orelse return Value.err(.value);
        const nr = re * c.re - im * c.im;
        const ni = re * c.im + im * c.re;
        re = nr;
        im = ni;
    }
    return formatComplex(ctx, re, im, if (suffix == 0) 'i' else suffix);
}

// ─── tests ───────────────────────────────────────────────────────

const testing = std.testing;

test "inventory: the frozen count is what the file holds" {
    var it = inventory();
    var n: usize = 0;
    while (it.next()) |_| n += 1;
    try testing.expectEqual(inventory_count, n);
}

test "inventory: names are unique, sorted, and fully tagged" {
    var it = inventory();
    var previous: []const u8 = "";
    while (it.next()) |e| {
        // Strictly ascending: uniqueness and order in one assertion.
        try testing.expect(std.mem.order(u8, previous, e.name) == .lt);
        previous = e.name;
        try testing.expect(e.name.len > 0);
        try testing.expect(e.milestone.len > 0);
        try testing.expect(e.batch.len > 0);
        try testing.expectEqual(@as(u8, 'M'), e.milestone[0]);
        for (e.name) |c| {
            try testing.expect(std.ascii.isUpper(c) or std.ascii.isDigit(c) or c == '.');
        }
    }
}

test "inventory: per-milestone counts reproduce the ladder" {
    // The ladder's per-row counts and this file are the same fact
    // written twice; if they ever disagree, the file wins and this test
    // says so out loud.
    const Expected = struct { milestone: []const u8, n: usize };
    const expected = [_]Expected{
        .{ .milestone = "M4c", .n = 20 },
        .{ .milestone = "M4d", .n = 17 },
        .{ .milestone = "M4e", .n = 22 },
        .{ .milestone = "M4f", .n = 19 },
        .{ .milestone = "M4g", .n = 15 },
        .{ .milestone = "M5a2", .n = 2 },
        .{ .milestone = "M7a", .n = 7 },
        .{ .milestone = "M7b2", .n = 6 },
        .{ .milestone = "M7b3", .n = 11 },
        .{ .milestone = "M8a", .n = 1 },
        .{ .milestone = "M8b", .n = 1 },
        .{ .milestone = "M8c", .n = 19 },
        .{ .milestone = "M9c1", .n = 7 },
        .{ .milestone = "M9c2", .n = 8 },
        .{ .milestone = "M9d", .n = 20 },
        .{ .milestone = "M10", .n = 8 },
    };

    var total: usize = 0;
    for (expected) |e| {
        var it = inventory();
        var n: usize = 0;
        while (it.next()) |entry| {
            if (std.mem.eql(u8, entry.milestone, e.milestone)) n += 1;
        }
        try testing.expectEqual(e.n, n);
        total += e.n;
    }
    // Every row belongs to one of the listed milestones — a typo in a
    // milestone tag would otherwise hide a function from the ladder.
    try testing.expectEqual(inventory_count, total);

    // The "Core gate" figure in the ladder is M4c + M4d + M4e.
    try testing.expectEqual(@as(usize, 59), expected[0].n + expected[1].n + expected[2].n);
}

// ─── M4c: the F1a-1 batch, against the frozen inventory ──────────

/// The batch this row ships, named the way the inventory names it. Both
/// halves are checked: a row tagged `M4c` that the registry cannot
/// answer is a missing function, and a registered function tagged `M4c`
/// that the file does not list is a substitution. §7 makes the file the
/// count source, so neither number is written down here.
const m4c_milestone = "M4c";
const m4c_batch = "F1a-1";

fn isM4c(e: InventoryEntry) bool {
    return std.mem.eql(u8, e.milestone, m4c_milestone) and
        std.mem.eql(u8, e.batch, m4c_batch);
}

test "M4c: the batch's size is regenerated from the inventory, never from prose" {
    // The ladder row says "20". This test does not: it counts the file,
    // and the ladder's number is checked against the same file by
    // `inventory: per-milestone counts reproduce the ladder`. If someone
    // adds a 21st F1a-1 row, that test fails on the ladder's count and
    // this one keeps holding the registry to whatever the file now says.
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (isM4c(e)) counted += 1;
    }
    try testing.expect(counted > 0);

    // Every `M4c`/`F1a-1` row resolves. This is the "no additions and no
    // substitutions" gate in the direction the file decides.
    var it2 = inventory();
    var resolved: usize = 0;
    while (it2.next()) |e| {
        if (!isM4c(e)) continue;
        const f = lookup(e.name) orelse {
            std.debug.print("F1a-1 name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        // `lookup` folds case, so a row spelled `Isna` would resolve to
        // `ISNA`; the table's own spelling is what ships.
        try testing.expectEqualStrings(e.name, f.name);
        resolved += 1;
    }
    try testing.expectEqual(counted, resolved);

    // …and in the other direction: a registered function whose inventory
    // row says `M4c` must be one the file lists under this batch. A
    // function this row invented would be registered, present in the
    // inventory under some *other* milestone, and caught by neither
    // half without this.
    var registered_m4c: usize = 0;
    for (&functions) |*f| {
        var it3 = inventory();
        while (it3.next()) |e| {
            if (!std.mem.eql(u8, e.name, f.name)) continue;
            if (std.mem.eql(u8, e.milestone, m4c_milestone)) {
                if (!isM4c(e)) {
                    std.debug.print("{s}: tagged {s} but batch {s}\n", .{ f.name, e.milestone, e.batch });
                    return error.BatchTagMismatch;
                }
                registered_m4c += 1;
            }
            break;
        }
    }
    try testing.expectEqual(counted, registered_m4c);
}

test "M4c: every F1a-1 row declares all five fields, and none of them by default" {
    // The struct-level guarantee is below (`the five required fields
    // have no defaults`); this is the row-level one. A field with no
    // default cannot be omitted, so "declared" is the compiler's job —
    // what is left to check is that what was declared says something.
    var it = inventory();
    var seen: usize = 0;
    while (it.next()) |e| {
        if (!isM4c(e)) continue;
        const f = lookup(e.name).?;
        seen += 1;

        try testing.expect(f.name.len > 0);
        try testing.expectEqualStrings(e.name, f.name);

        // Arity: a real range, with a repeating slot iff it is unbounded.
        if (f.arity.max) |max| try testing.expect(f.arity.min <= max);
        if (f.arity.max == null) try testing.expect(f.arity.rest.len > 0);
        // Coercion: the two per-slot tables address the same slots, and
        // a lazy slot lines up with the class that defers.
        try testing.expectEqual(f.arity.fixed.len, f.coercion.fixed.len);
        try testing.expectEqual(f.arity.rest.len, f.coercion.rest.len);
        for (f.arity.fixed, f.coercion.fixed) |l, c| try testing.expectEqual(l == .lazy, c == .lazy_any);
        for (f.arity.rest, f.coercion.rest) |l, c| try testing.expectEqual(l == .lazy, c == .lazy_any);
        // Volatility: nothing in F1a-1 is redrawn. Stated per row rather
        // than assumed, because `.stable` is also what a forgotten field
        // would have looked like if it had a default — which is why it
        // does not have one.
        try testing.expectEqual(Volatility.stable, f.volatility);
        // Propagation: §5.3c's classes, and F1a-1 uses exactly two of
        // them. `per_element` is the operators' and
        // `per_function_provenance` belongs to the counting family.
        try testing.expect(f.propagation == .observe or f.propagation == .propagate);
    }
    try testing.expect(seen > 0);
}

test "M4c: TRUE and FALSE carry the same five fields as every other row" {
    // They joined F1a-1 at M3a2 (decision 2) rather than being written
    // for it, so the row proves they are ordinary entries instead of
    // assuming it. Zero-argument is the shape most likely to have been
    // waved through.
    for ([_][]const u8{ "TRUE", "FALSE" }) |name| {
        const f = lookup(name).?;
        try testing.expectEqualStrings(name, f.name);
        try testing.expectEqual(@as(u8, 0), f.arity.min);
        try testing.expectEqual(@as(?u8, 0), f.arity.max);
        try testing.expectEqual(@as(usize, 0), f.arity.fixed.len);
        try testing.expectEqual(@as(usize, 0), f.coercion.fixed.len);
        try testing.expectEqual(Volatility.stable, f.volatility);
        try testing.expectEqual(value.PropagationClass.propagate, f.propagation);
        try testing.expectEqual(Form.plain, f.form);
        try testing.expect(f.impl != null);
        // A no-slot signature is not liftable: there is nothing to lift.
        try testing.expect(!f.liftable());
        try testing.expect(inInventory(name));
    }
}

test "M4c: the batch's propagation classes are the ones §5.3c assigns" {
    // Stated name by name because §5.3c's whole point is that the class
    // is per function: `ISERR` observes and `N` propagates, and they sit
    // two rows apart in the same table.
    const observers = [_][]const u8{
        "ISBLANK",  "ISERR",  "ISERROR", "ISLOGICAL", "ISNA",
        "ISNUMBER", "ISTEXT", "IF",      "IFERROR",   "IFNA",
        "IFS",      "SWITCH",
    };
    for (observers) |name| {
        try testing.expectEqual(value.PropagationClass.observe, lookup(name).?.propagation);
    }
    const propagators = [_][]const u8{ "AND", "OR", "NOT", "N", "T", "NA", "TRUE", "FALSE" };
    for (propagators) |name| {
        try testing.expectEqual(value.PropagationClass.propagate, lookup(name).?.propagation);
    }
    // Together they are the whole batch — so a name added to one list
    // and forgotten in the other cannot pass.
    var it = inventory();
    var n: usize = 0;
    while (it.next()) |e| {
        if (isM4c(e)) n += 1;
    }
    try testing.expectEqual(n, observers.len + propagators.len);
}

test "M4c: the lazy forms are exactly the three §5.3a defers" {
    // IFS and SWITCH are in this batch and are **eager** (§5.3a): Excel
    // evaluates every arm, observably. So they carry an `impl` and no
    // lazy slot, and IF/IFERROR/IFNA carry a form and no impl.
    for ([_][]const u8{ "IF", "IFERROR", "IFNA" }) |name| {
        const f = lookup(name).?;
        try testing.expect(f.form != .plain);
        try testing.expect(f.impl == null);
        var lazy_slots: usize = 0;
        for (f.arity.fixed) |l| {
            if (l == .lazy) lazy_slots += 1;
        }
        try testing.expect(lazy_slots > 0);
    }
    for ([_][]const u8{ "IFS", "SWITCH", "AND", "OR" }) |name| {
        const f = lookup(name).?;
        try testing.expectEqual(Form.plain, f.form);
        try testing.expect(f.impl != null);
        for (f.arity.fixed) |l| try testing.expectEqual(Laziness.eager, l);
        for (f.arity.rest) |l| try testing.expectEqual(Laziness.eager, l);
    }
}

// ─── M4d: the F1a-2 batch, against the frozen inventory ──────────

const m4d_milestone = "M4d";
const m4d_batch = "F1a-2";

fn isM4d(e: InventoryEntry) bool {
    return std.mem.eql(u8, e.milestone, m4d_milestone) and
        std.mem.eql(u8, e.batch, m4d_batch);
}

test "M4d: the batch's size is regenerated from the inventory, never from prose" {
    // The ladder row says "~17". This test does not say 17: it counts
    // the file. `inventory: per-milestone counts reproduce the ladder`
    // holds the ladder's own number to the same file, so an eighteenth
    // F1a-2 row fails there and is held to the registry here.
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (isM4d(e)) counted += 1;
    }
    try testing.expect(counted > 0);

    // Direction one — no omissions: every `M4d`/`F1a-2` row resolves,
    // under the file's own spelling and not merely case-insensitively.
    var it2 = inventory();
    var resolved: usize = 0;
    while (it2.next()) |e| {
        if (!isM4d(e)) continue;
        const f = lookup(e.name) orelse {
            std.debug.print("F1a-2 name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
        resolved += 1;
    }
    try testing.expectEqual(counted, resolved);

    // Direction two — no substitutions: a registered function whose
    // inventory row says `M4d` must be one the file lists under this
    // batch. A name this row invented would be registered and tagged to
    // some other milestone, and neither half above would have noticed.
    var registered: usize = 0;
    for (&functions) |*f| {
        var it3 = inventory();
        while (it3.next()) |e| {
            if (!std.mem.eql(u8, e.name, f.name)) continue;
            if (std.mem.eql(u8, e.milestone, m4d_milestone)) {
                if (!isM4d(e)) {
                    std.debug.print("{s}: tagged {s} but batch {s}\n", .{ f.name, e.milestone, e.batch });
                    return error.BatchTagMismatch;
                }
                registered += 1;
            }
            break;
        }
    }
    try testing.expectEqual(counted, registered);
}

test "M4d: every F1a-2 row declares all five fields, and none of them by default" {
    var it = inventory();
    var seen: usize = 0;
    var volatiles: usize = 0;
    while (it.next()) |e| {
        if (!isM4d(e)) continue;
        const f = lookup(e.name).?;
        seen += 1;

        try testing.expect(f.name.len > 0);
        try testing.expectEqualStrings(e.name, f.name);

        // Arity: a real range, bounded — nothing in F1a-2 is variadic,
        // so every row states a maximum and none carries a repeating
        // slot.
        try testing.expect(f.arity.max != null);
        try testing.expect(f.arity.min <= f.arity.max.?);
        try testing.expectEqual(@as(usize, 0), f.arity.rest.len);
        try testing.expectEqual(@as(usize, 0), f.coercion.rest.len);
        // Coercion: the two per-slot tables address the same slots, and
        // every declared slot of this batch is the numeric class. A
        // `.value_any` here would silently skip the coercion the
        // implementations rely on.
        try testing.expectEqual(f.arity.fixed.len, f.coercion.fixed.len);
        for (f.arity.fixed) |l| try testing.expectEqual(Laziness.eager, l);
        for (f.coercion.fixed) |c| try testing.expectEqual(CoercionClass.number, c);
        // Volatility: counted rather than assumed to be `.stable`,
        // because `.stable` is also what a forgotten field would look
        // like if the field had a default — which is why it has none.
        if (f.volatility == .volatile_fn) volatiles += 1;
        // Propagation: F1a-2 uses exactly one of §5.3c's four classes.
        // Nothing in it observes an error; a numeric function handed one
        // becomes it.
        try testing.expectEqual(value.PropagationClass.propagate, f.propagation);
        // Every row is eager and plain: no member of this batch defers
        // an argument, so none may carry a form.
        try testing.expectEqual(Form.plain, f.form);
        try testing.expect(f.impl != null);
    }
    try testing.expect(seen > 0);
    try testing.expectEqual(@as(usize, 2), volatiles);
}

test "M4d: SQRT and RAND carry the same five fields as the fifteen the row writes" {
    // They were registered at M3a2 as framework subjects rather than
    // written for this batch, so the row proves they are ordinary
    // entries instead of assuming it — the same treatment M4c gave TRUE
    // and FALSE, and for the same reason: an early row is the one most
    // likely to have been waved through.
    const sqrt = lookup("SQRT").?;
    try testing.expectEqualStrings("SQRT", sqrt.name);
    try testing.expectEqual(@as(u8, 1), sqrt.arity.min);
    try testing.expectEqual(@as(?u8, 1), sqrt.arity.max);
    try testing.expectEqual(@as(usize, 1), sqrt.coercion.fixed.len);
    try testing.expectEqual(CoercionClass.number, sqrt.coercion.at(0));
    try testing.expectEqual(Volatility.stable, sqrt.volatility);
    try testing.expectEqual(value.PropagationClass.propagate, sqrt.propagation);
    try testing.expect(sqrt.liftable());

    const rand = lookup("RAND").?;
    try testing.expectEqualStrings("RAND", rand.name);
    try testing.expectEqual(@as(u8, 0), rand.arity.min);
    try testing.expectEqual(@as(?u8, 0), rand.arity.max);
    try testing.expectEqual(@as(usize, 0), rand.coercion.fixed.len);
    try testing.expectEqual(Volatility.volatile_fn, rand.volatility);
    try testing.expectEqual(value.PropagationClass.propagate, rand.propagation);
    // No slot is nothing to lift, which is also true of PI.
    try testing.expect(!rand.liftable());
    try testing.expect(!lookup("PI").?.liftable());

    // Both are in the frozen file under this row, which is what makes
    // "pinned here" a statement about the inventory rather than a claim.
    var it = inventory();
    var found: usize = 0;
    while (it.next()) |e| {
        if (!isM4d(e)) continue;
        if (std.mem.eql(u8, e.name, "SQRT") or std.mem.eql(u8, e.name, "RAND")) found += 1;
    }
    try testing.expectEqual(@as(usize, 2), found);
}

test "M4d: the multi-argument names are derived from arity, not listed" {
    // §5.3c's error-order gate applies to every name taking more than
    // one argument, and `eval.zig` derives that set from the registry.
    // Here is the same set stated by hand — the two must agree, or one
    // of them is describing a table that no longer exists.
    const expected = [_][]const u8{
        "LOG",   "MOD",       "POWER",   "RANDBETWEEN",
        "ROUND", "ROUNDDOWN", "ROUNDUP", "TRUNC",
    };
    var it = inventory();
    var multi: usize = 0;
    while (it.next()) |e| {
        if (!isM4d(e)) continue;
        const f = lookup(e.name).?;
        if (f.arity.max.? <= 1) continue;
        multi += 1;
        var named = false;
        for (expected) |n| {
            if (std.mem.eql(u8, n, e.name)) named = true;
        }
        if (!named) {
            std.debug.print("multi-argument F1a-2 name not in the list: {s}\n", .{e.name});
            return error.UnlistedMultiArgFunction;
        }
    }
    try testing.expectEqual(expected.len, multi);

    // The two optional-argument rows, which are the only ones whose
    // minimum and maximum differ.
    try testing.expectEqual(@as(u8, 1), lookup("TRUNC").?.arity.min);
    try testing.expectEqual(@as(?u8, 2), lookup("TRUNC").?.arity.max);
    try testing.expectEqual(@as(u8, 1), lookup("LOG").?.arity.min);
    try testing.expectEqual(@as(?u8, 2), lookup("LOG").?.arity.max);
}

// ─── M4e: the F1b batch, against the frozen inventory ────────────

const m4e_milestone = "M4e";
const m4e_batch = "F1b";

fn isM4e(e: InventoryEntry) bool {
    return std.mem.eql(u8, e.milestone, m4e_milestone) and
        std.mem.eql(u8, e.batch, m4e_batch);
}

test "M4e: the batch's size is regenerated from the inventory, never from prose" {
    // The ladder row says "~22". This test does not say 22: it counts
    // the file, and `inventory: per-milestone counts reproduce the
    // ladder` holds the ladder's own number to the same file.
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (isM4e(e)) counted += 1;
    }
    try testing.expect(counted > 0);

    // Direction one — no omissions.
    var it2 = inventory();
    var resolved: usize = 0;
    while (it2.next()) |e| {
        if (!isM4e(e)) continue;
        const f = lookup(e.name) orelse {
            std.debug.print("F1b name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
        resolved += 1;
    }
    try testing.expectEqual(counted, resolved);

    // Direction two — no substitutions.
    var registered: usize = 0;
    for (&functions) |*f| {
        var it3 = inventory();
        while (it3.next()) |e| {
            if (!std.mem.eql(u8, e.name, f.name)) continue;
            if (std.mem.eql(u8, e.milestone, m4e_milestone)) {
                if (!isM4e(e)) {
                    std.debug.print("{s}: tagged {s} but batch {s}\n", .{ f.name, e.milestone, e.batch });
                    return error.BatchTagMismatch;
                }
                registered += 1;
            }
            break;
        }
    }
    try testing.expectEqual(counted, registered);
}

test "M4e: the Core gate is counted from the file, not read from the ladder" {
    // §7 makes the TSV the count source, and the ladder's "Core gate
    // 59" is the sum of three of its milestones. Counting it here from
    // the file means the ladder's figure and the registry meet at the
    // data: a twenty-third F1b row moves this number, and the only way
    // to keep the prose true is to change the prose.
    const rows = [_][]const u8{ "M4c", "M4d", "M4e" };
    var core: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (std.mem.eql(u8, e.milestone, m)) core += 1;
        }
    }
    try testing.expectEqual(@as(usize, 59), core);

    // …and every one of the fifty-nine resolves, which is what makes
    // "the gate closes at M4e" a statement about the registry rather
    // than about three counts that happen to add up.
    var closed: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("Core-gate name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.CoreGateIncomplete;
            }
            closed += 1;
        }
    }
    try testing.expectEqual(core, closed);
}

test "M4f: the ladder's running total is counted from the file too" {
    // Past the Core gate the ladder still carries a cumulative figure
    // (`D-2`: 59 + 19 = 78), and it is worth the same treatment — a
    // number in prose that nothing checks is a number that drifts. Four
    // milestones, counted, and every name resolving.
    const rows = [_][]const u8{ "M4c", "M4d", "M4e", "M4f" };
    var shipped: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("shipped name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.LadderTotalIncomplete;
            }
            shipped += 1;
        }
    }
    try testing.expectEqual(@as(usize, 78), shipped);
}

test "M4g: the running total moves with the batch, counted from the file" {
    const rows = [_][]const u8{ "M4c", "M4d", "M4e", "M4f", "M4g" };
    var shipped: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("shipped name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.LadderTotalIncomplete;
            }
            shipped += 1;
        }
    }
    try testing.expectEqual(@as(usize, 93), shipped);
}

test "M5a2: the running total moves with the two reference-producing rows" {
    // §7 makes the TSV the count source. `INDIRECT` and `OFFSET` were
    // always in it; what M5a2 changes is that they now RESOLVE, which is
    // the half a count cannot see on its own — hence the lookup below
    // rather than a bigger number alone.
    const rows = [_][]const u8{ "M4c", "M4d", "M4e", "M4f", "M4g", "M5a2" };
    var shipped: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("shipped name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.LadderTotalIncomplete;
            }
            shipped += 1;
        }
    }
    try testing.expectEqual(@as(usize, 95), shipped);
}

const m7a_milestone = "M7a";
const m7a_batch = "F2-DA";

fn isM7a(e: InventoryEntry) bool {
    return std.mem.eql(u8, e.milestone, m7a_milestone) and
        std.mem.eql(u8, e.batch, m7a_batch);
}

test "M7a: the batch's size is regenerated from the inventory, never from prose" {
    // The ladder row says "7". This test counts the file instead, the
    // same both-directions discipline every F-batch since M4c ships
    // under: every `M7a`/`F2-DA` row resolves, and every registered
    // function tagged `M7a` is listed under this batch.
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (isM7a(e)) counted += 1;
    }
    try testing.expect(counted > 0);

    var it2 = inventory();
    var resolved: usize = 0;
    while (it2.next()) |e| {
        if (!isM7a(e)) continue;
        const f = lookup(e.name) orelse {
            std.debug.print("F2-DA name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
        resolved += 1;
    }
    try testing.expectEqual(counted, resolved);

    var registered_m7a: usize = 0;
    for (&functions) |*f| {
        var it3 = inventory();
        while (it3.next()) |e| {
            if (!std.mem.eql(u8, e.name, f.name)) continue;
            if (std.mem.eql(u8, e.milestone, m7a_milestone)) {
                if (!isM7a(e)) {
                    std.debug.print("{s}: tagged {s} but batch {s}\n", .{ f.name, e.milestone, e.batch });
                    return error.BatchTagMismatch;
                }
                registered_m7a += 1;
            }
            break;
        }
    }
    try testing.expectEqual(counted, registered_m7a);
}

test "M7a: the running total moves with the batch, counted from the file" {
    const rows = [_][]const u8{ "M4c", "M4d", "M4e", "M4f", "M4g", "M5a2", "M7a" };
    var shipped: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("shipped name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.LadderTotalIncomplete;
            }
            shipped += 1;
        }
    }
    try testing.expectEqual(@as(usize, 102), shipped);
}

test "M7a: every F2-DA row declares all five fields, and its flags honestly" {
    // `da_aware` is the literal statement that a function consumes its
    // arrays itself — exactly the five whose grids arrive whole.
    // SEQUENCE and RANDARRAY only produce rectangles: their slots are
    // all scalar classes, so they lift like any other function, and
    // carrying the flag would claim a consumption that never happens.
    const da_aware = [_][]const u8{ "FILTER", "SORT", "SORTBY", "TRANSPOSE", "UNIQUE" };
    // SORT, SORTBY and UNIQUE order and equate text through
    // `collation_v1`; FILTER's include never compares text (it refuses
    // it) and TRANSPOSE compares nothing.
    const collated = [_][]const u8{ "SORT", "SORTBY", "UNIQUE" };

    var it = inventory();
    var seen: usize = 0;
    while (it.next()) |e| {
        if (!isM7a(e)) continue;
        const f = lookup(e.name).?;
        seen += 1;
        try testing.expect(f.form == .plain);
        try testing.expect(f.impl != null);
        try testing.expect(!f.reference_producing);
        try testing.expect(!f.platform_sensitive);
        try testing.expect(!f.cv_sensitive);
        try testing.expect(!f.epoch_sensitive);
        // The one volatile row is the per-element draw; everything else
        // is stable.
        const want_volatile = std.mem.eql(u8, e.name, "RANDARRAY");
        try testing.expectEqual(
            if (want_volatile) Volatility.volatile_fn else Volatility.stable,
            f.volatility,
        );
        var want_da = false;
        for (da_aware) |n| {
            if (std.mem.eql(u8, n, e.name)) want_da = true;
        }
        try testing.expectEqual(want_da, f.da_aware);
        // The flag and the shape it describes cannot disagree: a
        // da_aware function is precisely one the dispatcher must not
        // lift wholesale.
        try testing.expectEqual(want_da, !f.liftable());
        var want_coll = false;
        for (collated) |n| {
            if (std.mem.eql(u8, n, e.name)) want_coll = true;
        }
        try testing.expectEqual(want_coll, f.collation_sensitive);
        try testing.expectEqual(value.PropagationClass.propagate, f.propagation);
    }
    try testing.expectEqual(@as(usize, 7), seen);
}

const m7b2_milestone = "M7b2";
const m7b2_batch = "F2-criteria";

fn isM7b2(e: InventoryEntry) bool {
    return std.mem.eql(u8, e.milestone, m7b2_milestone) and
        std.mem.eql(u8, e.batch, m7b2_batch);
}

test "M7b2: the batch's size is regenerated from the inventory, never from prose" {
    // The ladder row says "6". This test counts the file instead, the
    // same both-directions discipline every F-batch since M4c ships
    // under: every `M7b2`/`F2-criteria` row resolves, and every
    // registered function tagged `M7b2` is listed under this batch.
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (isM7b2(e)) counted += 1;
    }
    try testing.expect(counted > 0);

    var it2 = inventory();
    var resolved: usize = 0;
    while (it2.next()) |e| {
        if (!isM7b2(e)) continue;
        const f = lookup(e.name) orelse {
            std.debug.print("F2-criteria name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
        resolved += 1;
    }
    try testing.expectEqual(counted, resolved);

    var registered_m7b2: usize = 0;
    for (&functions) |*f| {
        var it3 = inventory();
        while (it3.next()) |e| {
            if (!std.mem.eql(u8, e.name, f.name)) continue;
            if (std.mem.eql(u8, e.milestone, m7b2_milestone)) {
                if (!isM7b2(e)) {
                    std.debug.print("{s}: tagged {s} but batch {s}\n", .{ f.name, e.milestone, e.batch });
                    return error.BatchTagMismatch;
                }
                registered_m7b2 += 1;
            }
            break;
        }
    }
    try testing.expectEqual(counted, registered_m7b2);
}

test "M7b2: the running total moves with the batch, counted from the file" {
    const rows = [_][]const u8{ "M4c", "M4d", "M4e", "M4f", "M4g", "M5a2", "M7a", "M7b2" };
    var shipped: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("shipped name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.LadderTotalIncomplete;
            }
            shipped += 1;
        }
    }
    try testing.expectEqual(@as(usize, 108), shipped);
}

test "M7b2: every F2-criteria row declares all five fields, and its flags honestly" {
    // The five `*IFS` rows carry a `.reference` slot, so the dispatcher
    // must not lift them wholesale — `liftable()` is false by shape,
    // with no flag to keep honest. ADDRESS is the opposite: every slot
    // scalar, lifted like any other function. And only the criteria
    // matchers read text through `collation_v1`; ADDRESS compares
    // nothing.
    var it = inventory();
    var seen: usize = 0;
    while (it.next()) |e| {
        if (!isM7b2(e)) continue;
        const f = lookup(e.name).?;
        seen += 1;
        try testing.expect(f.form == .plain);
        try testing.expect(f.impl != null);
        try testing.expect(!f.reference_producing);
        try testing.expect(!f.da_aware);
        try testing.expect(!f.platform_sensitive);
        try testing.expect(!f.cv_sensitive);
        try testing.expect(!f.epoch_sensitive);
        try testing.expectEqual(Volatility.stable, f.volatility);

        const is_address = std.mem.eql(u8, e.name, "ADDRESS");
        try testing.expectEqual(!is_address, f.collation_sensitive);
        try testing.expectEqual(is_address, f.liftable());
        try testing.expectEqual(
            if (is_address) value.PropagationClass.propagate else value.PropagationClass.per_function_provenance,
            f.propagation,
        );
        if (!is_address) {
            // The alternating range/criterion tail, declared as the
            // same two-slot cycle `IFS` uses — and `COUNTIFS` alone
            // starts it at slot zero, having no aggregation range.
            try testing.expectEqual(@as(usize, 2), f.coercion.rest.len);
            try testing.expectEqual(CoercionClass.reference, f.coercion.rest[0]);
            try testing.expectEqual(CoercionClass.criteria, f.coercion.rest[1]);
            try testing.expectEqual(f.arity.max, null);
            const leading: usize = if (std.mem.eql(u8, e.name, "COUNTIFS")) 0 else 1;
            try testing.expectEqual(leading, f.coercion.fixed.len);
        }
    }
    try testing.expectEqual(@as(usize, 6), seen);
}

// ─── M8a: TEXT, against the frozen inventory ─────────────────────

test "M8a: the row's one name is regenerated from the inventory, never from prose" {
    // The ladder row ships exactly the names the file tags `M8a` — the
    // same both-directions discipline every batch since M4c, at n=1.
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M8a")) continue;
        counted += 1;
        const f = lookup(e.name) orelse {
            std.debug.print("M8a name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
        // The wiring facts the fixtures rely on: the value slot is
        // uncoerced, the epoch reaches the date sections.
        try testing.expectEqual(CoercionClass.value_any, f.coercion.at(0));
        try testing.expectEqual(CoercionClass.text, f.coercion.at(1));
        try testing.expect(f.epoch_sensitive);
    }
    try testing.expect(counted > 0);
}

// ─── M8b: PROPER, against the frozen inventory ────────────────────

test "M8b: the row's one name is regenerated from the inventory, never from prose" {
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M8b")) continue;
        counted += 1;
        const f = lookup(e.name) orelse {
            std.debug.print("M8b name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
        // The wiring facts the fixtures rely on: one eager text slot,
        // and nothing epoch-shaped on a whole-string row.
        try testing.expectEqual(@as(u8, 1), f.arity.min);
        try testing.expectEqual(@as(?u8, 1), f.arity.max);
        try testing.expectEqual(CoercionClass.text, f.coercion.at(0));
        try testing.expect(!f.epoch_sensitive);
    }
    try testing.expect(counted > 0);
}

// ─── M8c: the F3 batch, against the frozen inventory ────────────

test "M8c: the batch's size is regenerated from the inventory, never from prose" {
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M8c")) continue;
        counted += 1;
        try testing.expectEqualStrings("F3", e.batch);
        const f = lookup(e.name) orelse {
            std.debug.print("M8c name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
    }
    // Nineteen, counted from the file: the ladder prose folds the two
    // `.INTL` variants into their parents and says seventeen — the TSV
    // is the count source, and it holds one row per name.
    try testing.expectEqual(@as(usize, 19), counted);
}

test "M8c: every F3 row declares its flags honestly" {
    // The epoch flag follows what a function READS, not what family it
    // is in: everything that opens the calendar or a week boundary is
    // flagged, and the two that are pure serial or code-point
    // arithmetic are not — DAYS is TIME's honesty (§7), and the
    // UNICHAR/UNICODE pair is CHAR/CODE without the platform, which is
    // the entire difference between the pairs.
    const epoch_flagged = [_][]const u8{
        "DAYS360",     "DATEDIF",          "YEARFRAC", "ISOWEEKNUM",   "WEEKNUM",
        "NETWORKDAYS", "NETWORKDAYS.INTL", "WORKDAY",  "WORKDAY.INTL",
    };
    var it = inventory();
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M8c")) continue;
        const f = lookup(e.name).?;
        var expect_epoch = false;
        for (epoch_flagged) |n| {
            if (std.mem.eql(u8, n, e.name)) expect_epoch = true;
        }
        try testing.expectEqual(expect_epoch, f.epoch_sensitive);
        try testing.expectEqual(Volatility.stable, f.volatility);
        try testing.expect(!f.platform_sensitive);
        // §5.4b's match-policy row, as registry data: UNICODE raw like
        // CODE, the TEXTBEFORE family arg-selected, everything else on
        // the default.
        const expected_policy: value.MatchPolicy = if (std.mem.eql(u8, e.name, "UNICODE"))
            .raw
        else if (std.mem.eql(u8, e.name, "TEXTBEFORE") or
            std.mem.eql(u8, e.name, "TEXTAFTER") or
            std.mem.eql(u8, e.name, "TEXTSPLIT"))
            .arg_selected
        else
            .folded;
        try testing.expectEqual(expected_policy, f.match_policy);
    }
}

// ─── M9c1: the F4a-TVM batch, against the frozen inventory ───────

test "M9c1: the batch's size is regenerated from the inventory, never from prose" {
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M9c1")) continue;
        counted += 1;
        try testing.expectEqualStrings("F4a-TVM", e.batch);
        const f = lookup(e.name) orelse {
            std.debug.print("M9c1 name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
    }
    // Seven, counted from the file — the frozen list the ladder calls
    // by name: PMT, IPMT, PPMT, PV, FV, RATE, NPER.
    try testing.expectEqual(@as(usize, 7), counted);

    // The other direction: a registered function tagged `M9c1` must be
    // one the file lists under this batch — a function this row
    // invented would be caught by neither half without it.
    var registered: usize = 0;
    for (&functions) |*f| {
        var it2 = inventory();
        while (it2.next()) |e| {
            if (!std.mem.eql(u8, e.name, f.name)) continue;
            if (std.mem.eql(u8, e.milestone, "M9c1")) registered += 1;
            break;
        }
    }
    try testing.expectEqual(counted, registered);
}

test "M9c1: every F4a-TVM row declares its flags honestly" {
    // Pure arithmetic, all seven: no epoch, no code page, no
    // compatibility version, no collation, no draw — and every slot a
    // scalar number, so the whole batch lifts elementwise like the
    // math functions beside it. The interesting flag is the one that
    // is NOT here: `RATE` iterates, and iteration is charged to the
    // shared `WorkBudget`, not declared in the table — cost is a
    // budget's business, not a registry row's.
    var it = inventory();
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M9c1")) continue;
        const f = lookup(e.name).?;
        try testing.expectEqual(Volatility.stable, f.volatility);
        try testing.expectEqual(value.PropagationClass.propagate, f.propagation);
        try testing.expect(!f.epoch_sensitive);
        try testing.expect(!f.platform_sensitive);
        try testing.expect(!f.cv_sensitive);
        try testing.expect(!f.collation_sensitive);
        try testing.expect(!f.reference_producing);
        try testing.expect(!f.da_aware);
        try testing.expectEqual(value.MatchPolicy.folded, f.match_policy);
        try testing.expect(f.liftable());
    }
}

test "M9c1: the running total moves with the batch, counted from the file" {
    const rows = [_][]const u8{ "M4c", "M4d", "M4e", "M4f", "M4g", "M5a2", "M7a", "M7b2", "M7b3", "M8a", "M8b", "M8c", "M9c1" };
    var shipped: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("shipped name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.LadderTotalIncomplete;
            }
            shipped += 1;
        }
    }
    try testing.expectEqual(@as(usize, 147), shipped);
}

// ─── M9c2: the F4a-flows batch, against the frozen inventory ─────

test "M9c2: the batch's size is regenerated from the inventory, never from prose" {
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M9c2")) continue;
        counted += 1;
        try testing.expectEqualStrings("F4a-flows", e.batch);
        const f = lookup(e.name) orelse {
            std.debug.print("M9c2 name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
    }
    // Eight, counted from the file — the frozen list the ladder calls
    // by name: NPV, IRR, XNPV, XIRR, SLN, SYD, DB, DDB.
    try testing.expectEqual(@as(usize, 8), counted);

    // The other direction: a registered function tagged `M9c2` must be
    // one the file lists under this batch.
    var registered: usize = 0;
    for (&functions) |*f| {
        var it2 = inventory();
        while (it2.next()) |e| {
            if (!std.mem.eql(u8, e.name, f.name)) continue;
            if (std.mem.eql(u8, e.milestone, "M9c2")) registered += 1;
            break;
        }
    }
    try testing.expectEqual(counted, registered);
}

fn m9c2NameIn(name: []const u8, list: []const []const u8) bool {
    for (list) |n| {
        if (std.mem.eql(u8, name, n)) return true;
    }
    return false;
}

test "M9c2: every F4a-flows row declares its flags honestly" {
    // The batch splits where M9c1's did not. The four schedule readers
    // take ranges, so they are NOT liftable — an aggregate slot is a
    // collection, not a scalar to broadcast over. XNPV and XIRR read
    // date serials under the active epoch and are the batch's only
    // `epoch_sensitive` rows. And propagation follows M7b3's
    // shape rule: collection-first names (IRR, XIRR — a guess slot
    // trails the fold) take §5.3c's declaration order themselves;
    // everything else lets the dispatcher propagate.
    const range_takers = [_][]const u8{ "NPV", "IRR", "XNPV", "XIRR" };
    const dated = [_][]const u8{ "XNPV", "XIRR" };
    const collection_first = [_][]const u8{ "IRR", "XIRR" };
    var it = inventory();
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M9c2")) continue;
        const f = lookup(e.name).?;
        try testing.expectEqual(Volatility.stable, f.volatility);
        try testing.expect(!f.platform_sensitive);
        try testing.expect(!f.cv_sensitive);
        try testing.expect(!f.collation_sensitive);
        try testing.expect(!f.reference_producing);
        try testing.expect(!f.da_aware);
        try testing.expectEqual(value.MatchPolicy.folded, f.match_policy);
        try testing.expectEqual(!m9c2NameIn(e.name, &range_takers), f.liftable());
        try testing.expectEqual(m9c2NameIn(e.name, &dated), f.epoch_sensitive);
        const expected: value.PropagationClass = if (m9c2NameIn(e.name, &collection_first))
            .per_function_provenance
        else
            .propagate;
        try testing.expectEqual(expected, f.propagation);
    }
}

test "M9c2: the running total moves with the batch, counted from the file" {
    const rows = [_][]const u8{ "M4c", "M4d", "M4e", "M4f", "M4g", "M5a2", "M7a", "M7b2", "M7b3", "M8a", "M8b", "M8c", "M9c1", "M9c2" };
    var shipped: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("shipped name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.LadderTotalIncomplete;
            }
            shipped += 1;
        }
    }
    try testing.expectEqual(@as(usize, 155), shipped);
}

const m7b3_milestone = "M7b3";
const m7b3_batch = "F2-stats";

fn isM7b3(e: InventoryEntry) bool {
    return std.mem.eql(u8, e.milestone, m7b3_milestone) and
        std.mem.eql(u8, e.batch, m7b3_batch);
}

test "M7b3: the batch's size is regenerated from the inventory, never from prose" {
    // The ladder row says "11". This test counts the file instead, the
    // same both-directions discipline every F-batch since M4c ships
    // under: every `M7b3`/`F2-stats` row resolves, and every
    // registered function tagged `M7b3` is listed under this batch.
    var it = inventory();
    var counted: usize = 0;
    while (it.next()) |e| {
        if (isM7b3(e)) counted += 1;
    }
    try testing.expect(counted > 0);

    var it2 = inventory();
    var resolved: usize = 0;
    while (it2.next()) |e| {
        if (!isM7b3(e)) continue;
        const f = lookup(e.name) orelse {
            std.debug.print("F2-stats name not registered: {s}\n", .{e.name});
            return error.UnregisteredBatchFunction;
        };
        try testing.expectEqualStrings(e.name, f.name);
        resolved += 1;
    }
    try testing.expectEqual(counted, resolved);

    var registered_m7b3: usize = 0;
    for (&functions) |*f| {
        var it3 = inventory();
        while (it3.next()) |e| {
            if (!std.mem.eql(u8, e.name, f.name)) continue;
            if (std.mem.eql(u8, e.milestone, m7b3_milestone)) {
                if (!isM7b3(e)) {
                    std.debug.print("{s}: tagged {s} but batch {s}\n", .{ f.name, e.milestone, e.batch });
                    return error.BatchTagMismatch;
                }
                registered_m7b3 += 1;
            }
            break;
        }
    }
    try testing.expectEqual(counted, registered_m7b3);
}

test "M7b3: the running total moves with the batch, counted from the file" {
    const rows = [_][]const u8{ "M4c", "M4d", "M4e", "M4f", "M4g", "M5a2", "M7a", "M7b2", "M7b3", "M8a", "M8b", "M8c" };
    var shipped: usize = 0;
    for (rows) |m| {
        var it = inventory();
        while (it.next()) |e| {
            if (!std.mem.eql(u8, e.milestone, m)) continue;
            if (lookup(e.name) == null) {
                std.debug.print("shipped name does not resolve: {s} ({s})\n", .{ e.name, m });
                return error.LadderTotalIncomplete;
            }
            shipped += 1;
        }
    }
    try testing.expectEqual(@as(usize, 140), shipped);
}

test "M7b3: every F2-stats row declares all five fields, and its flags honestly" {
    // Every name carries an `.aggregate` slot, so none lifts wholesale
    // — `liftable()` is false by shape — and none compares text, so
    // none is `collation_sensitive`: MIN/MAX's §5.4b exception extends
    // to the whole family. An error inside a range is the fold's error
    // — the opposite side of §5.3c's line from the criteria family
    // beside them — but the CLASS splits by shape: the variadic six
    // are `.propagate` (every slot is `.aggregate`, so the collector
    // sees everything in order), while the fixed five carry a scalar
    // slot beside a reference the dispatcher cannot see inside, and
    // take declaration order themselves, the lookups' way.
    var it = inventory();
    var seen: usize = 0;
    while (it.next()) |e| {
        if (!isM7b3(e)) continue;
        const f = lookup(e.name).?;
        seen += 1;
        try testing.expect(f.form == .plain);
        try testing.expect(f.impl != null);
        try testing.expect(!f.reference_producing);
        try testing.expect(!f.da_aware);
        try testing.expect(!f.platform_sensitive);
        try testing.expect(!f.cv_sensitive);
        try testing.expect(!f.epoch_sensitive);
        try testing.expect(!f.collation_sensitive);
        try testing.expect(!f.liftable());
        try testing.expectEqual(Volatility.stable, f.volatility);
        try testing.expectEqual(
            if (f.arity.max == null) value.PropagationClass.propagate else value.PropagationClass.per_function_provenance,
            f.propagation,
        );

        if (f.arity.max == null) {
            // The six variadic names: AVERAGE's shape, one `.aggregate`
            // slot cycling — the shared collection is declared here.
            try testing.expectEqual(@as(u8, 1), f.arity.min);
            try testing.expectEqual(@as(usize, 0), f.coercion.fixed.len);
            try testing.expectEqual(@as(usize, 1), f.coercion.rest.len);
            try testing.expectEqual(CoercionClass.aggregate, f.coercion.rest[0]);
        } else if (std.mem.eql(u8, e.name, "RANK.EQ")) {
            try testing.expectEqual(@as(u8, 2), f.arity.min);
            try testing.expectEqual(@as(?u8, 3), f.arity.max);
            try testing.expectEqual(CoercionClass.number, f.coercion.fixed[0]);
            try testing.expectEqual(CoercionClass.aggregate, f.coercion.fixed[1]);
            try testing.expectEqual(CoercionClass.number, f.coercion.fixed[2]);
        } else {
            // The four fixed order statistics: the collection, then a
            // scalar rank/knot the mixed-signature lift may still
            // spread (§5.3b).
            try testing.expectEqual(@as(u8, 2), f.arity.min);
            try testing.expectEqual(@as(?u8, 2), f.arity.max);
            try testing.expectEqual(CoercionClass.aggregate, f.coercion.fixed[0]);
            try testing.expectEqual(CoercionClass.number, f.coercion.fixed[1]);
        }
    }
    try testing.expectEqual(@as(usize, 11), seen);
}

test "M5a2: both reference-producing rows are complete, and they are the only two" {
    // §7 lists exactly two reference-producing rows, and M4e's decision
    // 11 deferred `INDEX`'s range form on the strength of that. If a
    // third appeared, that deferral would silently stop being true.
    const expected = [_][]const u8{ "INDIRECT", "OFFSET" };
    var producing: usize = 0;
    for (&functions) |*f| {
        if (!f.reference_producing) continue;
        producing += 1;
        var named = false;
        for (expected) |n| {
            if (std.mem.eql(u8, n, f.name)) named = true;
        }
        if (!named) {
            std.debug.print("unexpected reference-producing row: {s}\n", .{f.name});
            return error.UnexpectedReferenceProducer;
        }
    }
    try testing.expectEqual(expected.len, producing);
    // `INDEX` is the row the deferral is about, so it is asserted by
    // name rather than left to the count.
    try testing.expect(!lookup("INDEX").?.reference_producing);

    // "Complete" means every field §7 requires is answered and the
    // implementation is reachable — not that a name is in the table.
    for (expected) |n| {
        const f = lookup(n).?;
        try testing.expectEqual(Form.plain, f.form);
        try testing.expect(f.impl != null);
        try testing.expectEqual(Volatility.volatile_fn, f.volatility);
        try testing.expectEqual(f.arity.fixed.len, f.coercion.fixed.len);
        try testing.expectEqual(f.arity.rest.len, f.coercion.rest.len);
        // Neither reads text through the comparator nor indexes a
        // string, so neither of M4f's two flags belongs to them.
        try testing.expect(!f.collation_sensitive);
        try testing.expect(!f.cv_sensitive);
        try testing.expect(!f.epoch_sensitive);
        // A reference producer is never lifted elementwise: its first
        // slot is a reference or a text spelling of one, and lifting
        // would ask what `OFFSET({A1,B1},…)` means. Nothing does.
        try testing.expect(!f.da_aware);
    }
    try testing.expect(!lookup("OFFSET").?.liftable());
}

test "M4g: every F1c-date row declares all five fields, and its epoch honestly" {
    var it = inventory();
    var seen: usize = 0;
    var epoch_rows: usize = 0;
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M4g")) continue;
        const f = lookup(e.name).?;
        seen += 1;
        if (f.epoch_sensitive) epoch_rows += 1;

        try testing.expectEqualStrings(e.name, f.name);
        try testing.expectEqual(f.arity.fixed.len, f.coercion.fixed.len);
        try testing.expectEqual(f.arity.rest.len, f.coercion.rest.len);
        try testing.expectEqual(Form.plain, f.form);
        try testing.expect(f.impl != null);
        // A date function reads no text through the comparator and
        // indexes no string, so neither of M4f's two flags belongs to
        // any of them — asserted so a later row cannot set one by
        // copying a neighbour.
        try testing.expect(!f.collation_sensitive);
        try testing.expect(!f.cv_sensitive);
        try testing.expect(!f.reference_producing);
        try testing.expect(!f.da_aware);
    }
    try testing.expectEqual(@as(usize, 15), seen);
    // Ten of the fifteen depend on the epoch; the five that do not are
    // the clock (TIME/HOUR/MINUTE/SECOND) and TIMEVALUE.
    try testing.expectEqual(@as(usize, 10), epoch_rows);
}

test "M4f: every F1c row declares all five fields, and its policy explicitly" {
    // The same five-field check M4d and M4e applied, plus the two pieces
    // of metadata §5.4b makes this batch responsible for: a match policy
    // and a compatibility-version flag. Neither may be left to a default
    // that happens to be right.
    var it = inventory();
    var seen: usize = 0;
    while (it.next()) |e| {
        if (!std.mem.eql(u8, e.milestone, "M4f")) continue;
        const f = lookup(e.name).?;
        seen += 1;

        try testing.expectEqualStrings(e.name, f.name);
        try testing.expect(f.arity.min <= f.arity.max orelse 255);
        try testing.expect(f.arity.fixed.len + f.arity.rest.len > 0);
        try testing.expectEqual(f.arity.fixed.len, f.coercion.fixed.len);
        try testing.expectEqual(f.arity.rest.len, f.coercion.rest.len);
        // Every text row is a plain form with an implementation: nothing
        // in F1c defers an argument.
        try testing.expectEqual(Form.plain, f.form);
        try testing.expect(f.impl != null);
        // …and none of them is volatile, reference-producing, or
        // DA-aware, which is worth asserting because all three are
        // properties a later batch will add to functions that look
        // like these.
        try testing.expectEqual(Volatility.stable, f.volatility);
        try testing.expect(!f.reference_producing);
        try testing.expect(!f.da_aware);
    }
    try testing.expectEqual(@as(usize, 19), seen);
}

test "M4e: every F1b row declares all five fields, and none of them by default" {
    var it = inventory();
    var seen: usize = 0;
    while (it.next()) |e| {
        if (!isM4e(e)) continue;
        const f = lookup(e.name).?;
        seen += 1;

        try testing.expect(f.name.len > 0);
        try testing.expectEqualStrings(e.name, f.name);

        // Arity: a real range, with a repeating slot iff unbounded.
        if (f.arity.max) |max| try testing.expect(f.arity.min <= max);
        if (f.arity.max == null) try testing.expect(f.arity.rest.len > 0);
        // Coercion: the two per-slot tables address the same slots, and
        // a lazy slot lines up with the class that defers. `CHOOSE` is
        // the only row here with one.
        try testing.expectEqual(f.arity.fixed.len, f.coercion.fixed.len);
        try testing.expectEqual(f.arity.rest.len, f.coercion.rest.len);
        for (f.arity.fixed, f.coercion.fixed) |l, c| try testing.expectEqual(l == .lazy, c == .lazy_any);
        for (f.arity.rest, f.coercion.rest) |l, c| try testing.expectEqual(l == .lazy, c == .lazy_any);
        // Volatility: nothing in F1b is redrawn. Stated per row rather
        // than assumed, because `.stable` is also what a forgotten
        // field would look like if the field had a default.
        try testing.expectEqual(Volatility.stable, f.volatility);
        // Propagation: F1b uses three of §5.3c's four classes, and
        // `per_element` — the operators' — is not one of them.
        try testing.expect(f.propagation != .per_element);
        // No member of this batch is lifted elementwise: every one of
        // them consumes a range, an array, or a raw value itself.
        // `da_aware` spilling is M7a's decision, not this row's.
        try testing.expect(!f.liftable());
        try testing.expect(!f.da_aware);
        try testing.expect(!f.reference_producing);
    }
    try testing.expect(seen > 0);
}

test "M4e: the seven framework subjects carry the same five fields as the fifteen the row writes" {
    // SUM, COUNT, COUNTA, COUNTBLANK, COUNTIF, SUMIF and CHOOSE were
    // registered at M3a2 to exercise the framework, not because their
    // row had run (M4c decision 12). M4e pins them where they stand —
    // the same treatment M4d gave SQRT and RAND, and for the same
    // reason: the rows written first are the ones most likely to have
    // been waved through.
    const pinned = [_][]const u8{
        "SUM",     "COUNT", "COUNTA", "COUNTBLANK",
        "COUNTIF", "SUMIF", "CHOOSE",
    };
    for (pinned) |name| {
        const f = lookup(name).?;
        try testing.expectEqualStrings(name, f.name);
        try testing.expect(f.arity.min >= 1);
        try testing.expectEqual(f.arity.fixed.len, f.coercion.fixed.len);
        try testing.expectEqual(f.arity.rest.len, f.coercion.rest.len);
        try testing.expectEqual(Volatility.stable, f.volatility);
        try testing.expect(f.propagation != .per_element);
        // Their table rows have NOT moved: `lookup` finds them where
        // M3a2 put them, and the proof they belong to this batch is the
        // inventory, not their position in the array.
        try testing.expect(inInventory(name));
        var it = inventory();
        var tagged = false;
        while (it.next()) |e| {
            if (std.mem.eql(u8, e.name, name)) tagged = isM4e(e);
        }
        if (!tagged) {
            std.debug.print("{s} is pinned by M4e but the file does not tag it F1b\n", .{name});
            return error.PinnedOutsideBatch;
        }
    }

    // `CHOOSE` is the batch's one deferring form, and the only one of
    // the seven that carries no `impl` — laziness lives in the
    // evaluator because deferring an arm means holding an AST index.
    const choose = lookup("CHOOSE").?;
    try testing.expectEqual(Form.choose_form, choose.form);
    try testing.expect(choose.impl == null);
    try testing.expectEqual(Laziness.lazy, choose.arity.at(1));
    try testing.expectEqual(Laziness.eager, choose.arity.at(0));
}

test "M4e: the batch's propagation classes are the ones §5.3c assigns" {
    // Stated name by name, because §5.3c's whole point is that the
    // class is per function and never per family: `COUNT` and `SUM`
    // are neighbours in the same table and carry different classes,
    // and so do `COUNTA` and `AVERAGE`.
    // `per_function_provenance` is the class for a function whose
    // answer depends on WHERE an error was found, not merely on
    // whether there was one. The counting family is §5.3c's own
    // example; the five lookups join it because an error inside a
    // lookup table is a value the lookup may return rather than an
    // error the lookup becomes.
    const provenance = [_][]const u8{
        "COUNT", "COUNTA",    "COUNTBLANK", "COUNTIF",
        "SUMIF", "AVERAGEIF", "VLOOKUP",    "HLOOKUP",
        "MATCH", "XLOOKUP",   "XMATCH",
    };
    for (provenance) |name| {
        try testing.expectEqual(
            value.PropagationClass.per_function_provenance,
            lookup(name).?.propagation,
        );
    }
    const propagators = [_][]const u8{
        "SUM",   "AVERAGE", "MIN",    "MAX",  "SUMPRODUCT",
        "INDEX", "ROW",     "COLUMN", "ROWS", "COLUMNS",
    };
    for (propagators) |name| {
        try testing.expectEqual(value.PropagationClass.propagate, lookup(name).?.propagation);
    }
    // `CHOOSE` observes: it takes an index and hands back an arm, and
    // an error in an arm it did not take is not its error.
    try testing.expectEqual(value.PropagationClass.observe, lookup("CHOOSE").?.propagation);

    // Together the three lists are the whole batch, so a name added to
    // one and forgotten in another cannot pass.
    var it = inventory();
    var n: usize = 0;
    while (it.next()) |e| {
        if (isM4e(e)) n += 1;
    }
    try testing.expectEqual(n, provenance.len + propagators.len + 1);
}

test "M4e: MIN and MAX are out of the comparator, the five lookups are in it" {
    // §5.4b's one named exception (plan revision 15, change 8). The
    // split is registry data rather than a comment, because the flag is
    // what a later collation change reads to know what it affects.
    for ([_][]const u8{ "MIN", "MAX" }) |name| {
        try testing.expect(!lookup(name).?.collation_sensitive);
    }
    for ([_][]const u8{ "VLOOKUP", "HLOOKUP", "MATCH", "XLOOKUP", "XMATCH" }) |name| {
        try testing.expect(lookup(name).?.collation_sensitive);
    }
    // …and the whole batch, in both directions, so a sixth lookup
    // added later cannot ship uncollated and a third extreme cannot
    // ship collated.
    const sensitive = [_][]const u8{
        "COUNTIF", "SUMIF", "AVERAGEIF", "VLOOKUP",
        "HLOOKUP", "MATCH", "XLOOKUP",   "XMATCH",
    };
    var it = inventory();
    while (it.next()) |e| {
        if (!isM4e(e)) continue;
        var listed = false;
        for (sensitive) |s| {
            if (std.mem.eql(u8, s, e.name)) listed = true;
        }
        if (listed != lookup(e.name).?.collation_sensitive) {
            std.debug.print("{s}: collation_sensitive={} but the list says {}\n", .{
                e.name,
                lookup(e.name).?.collation_sensitive,
                listed,
            });
            return error.CollationFlagMismatch;
        }
    }
}

test "M4e: the multi-argument names are derived from arity, not listed" {
    // The same gate M4d applied, over a batch where most names take
    // more than one argument rather than most taking one. The list is
    // checked against the registry's own arity so a function that
    // gains an argument later cannot slip past unordered.
    const expected = [_][]const u8{
        "AVERAGE", "AVERAGEIF", "CHOOSE", "COUNT",      "COUNTA",
        "COUNTIF", "HLOOKUP",   "INDEX",  "MATCH",      "MAX",
        "MIN",     "SUM",       "SUMIF",  "SUMPRODUCT", "VLOOKUP",
        "XLOOKUP", "XMATCH",
    };
    var it = inventory();
    var multi: usize = 0;
    while (it.next()) |e| {
        if (!isM4e(e)) continue;
        const f = lookup(e.name).?;
        // Unbounded arity is multi-argument by construction.
        if (f.arity.max) |max| {
            if (max <= 1) continue;
        }
        multi += 1;
        var named = false;
        for (expected) |n| {
            if (std.mem.eql(u8, n, e.name)) named = true;
        }
        if (!named) {
            std.debug.print("multi-argument F1b name not in the list: {s}\n", .{e.name});
            return error.UnlistedMultiArgFunction;
        }
    }
    try testing.expectEqual(expected.len, multi);

    // The five single-argument rows: the three position names that take
    // one reference, and `COUNTBLANK`. `ROW`/`COLUMN` reach zero, which
    // is what makes them the registry's only site-dependent rows.
    try testing.expectEqual(@as(u8, 0), lookup("ROW").?.arity.min);
    try testing.expectEqual(@as(?u8, 1), lookup("ROW").?.arity.max);
    try testing.expectEqual(@as(u8, 0), lookup("COLUMN").?.arity.min);
    try testing.expectEqual(@as(?u8, 1), lookup("COLUMN").?.arity.max);
    for ([_][]const u8{ "ROWS", "COLUMNS", "COUNTBLANK" }) |name| {
        try testing.expectEqual(@as(u8, 1), lookup(name).?.arity.min);
        try testing.expectEqual(@as(?u8, 1), lookup(name).?.arity.max);
    }
}

test "registry: the five required fields have no defaults" {
    // "Declares" is enforced by the type, not by review: a field with a
    // default can be omitted, and an omitted propagation class is how
    // `COUNTA` quietly becomes `COUNT`.
    const required = [_][]const u8{ "name", "arity", "coercion", "volatility", "propagation" };
    var found: usize = 0;
    inline for (required) |want| {
        inline for (@typeInfo(Function).@"struct".field_names, @typeInfo(Function).@"struct".field_attrs) |f, attrs| {
            if (comptime std.mem.eql(u8, f, want)) {
                found += 1;
                try testing.expect(attrs.default_value_ptr == null);
            }
        }
    }
    try testing.expectEqual(required.len, found);

    // …and they are the ONLY fields without one. Checked in this
    // direction too because §7 names five: a sixth mandatory field is a
    // spec change, and a five that quietly became four is the failure
    // this test exists to catch. Both are `@typeInfo` questions, and
    // only asking one of them would leave half the claim untested.
    var mandatory: usize = 0;
    inline for (@typeInfo(Function).@"struct".field_attrs) |attrs| {
        if (attrs.default_value_ptr == null) mandatory += 1;
    }
    try testing.expectEqual(required.len, mandatory);
}

test "registry: every entry declares all five fields coherently" {
    try testing.expect(functions.len > 0);
    for (&functions) |*f| {
        try testing.expect(f.name.len > 0);
        try testing.expect(f.arity.min <= f.arity.max orelse 255);
        try testing.expectEqual(f.arity.fixed.len, f.coercion.fixed.len);
        try testing.expectEqual(f.arity.rest.len, f.coercion.rest.len);
        // Volatility and propagation are enums with no "unset" member,
        // so declaring them is all there is to check — but a lazy slot
        // must line up with a `lazy_any` class, or the dispatcher would
        // evaluate an arm the form means to defer.
        for (f.arity.fixed, f.coercion.fixed) |l, c| {
            try testing.expectEqual(l == .lazy, c == .lazy_any);
        }
        for (f.arity.rest, f.coercion.rest) |l, c| {
            try testing.expectEqual(l == .lazy, c == .lazy_any);
        }
        _ = f.volatility;
        _ = f.propagation;
    }
}

test "registry: every implemented function is in the frozen inventory" {
    for (&functions) |*f| {
        if (!inInventory(f.name)) {
            std.debug.print("registered but not frozen: {s}\n", .{f.name});
            return error.UnfrozenFunction;
        }
    }
}

test "registry: lookup is case-insensitive and rejects unknown names" {
    try testing.expect(lookup("sum") != null);
    try testing.expect(lookup("SuM") != null);
    try testing.expectEqualStrings("SUM", lookup("sum").?.name);
    // The canonical-unregistered pin retired here at M9d. A name the
    // inventory held with no registry row stood on this line while the
    // ladder climbed — `VLOOKUP` until M4e, `MEDIAN` until M7b3,
    // `TEXT` until M8a, `PROPER` until M8b, `NUMBERVALUE` until M8c,
    // `PMT` until M9c1, `NPV` until M9c2, `CONVERT` until M9d — and
    // M9d registered the last batch, so the pin has no successor name.
    // Its retirement is the closed-world assertion: every frozen name
    // resolves, which with `every implemented function is in the
    // frozen inventory` above makes registry and inventory the same
    // 183 names in both directions.
    var it = inventory();
    while (it.next()) |e| {
        if (lookup(e.name) == null) {
            std.debug.print("frozen but unregistered: {s}\n", .{e.name});
            return error.UnregisteredInventoryName;
        }
    }
    // The canonical example is now a name the inventory EXCLUDES —
    // permanent by construction, because §7 makes adding a row a
    // ladder change, not an implementation detail.
    try testing.expect(lookup("IMDIV") == null);
    try testing.expect(!inInventory("IMDIV"));
    try testing.expect(lookup("NOTAFUNCTION") == null);
}

test "M9d: convert units are unique and resolve exact-name-first" {
    for (units, 0..) |a, i| {
        for (units[i + 1 ..]) |b| {
            try testing.expect(!std.mem.eql(u8, a.name, b.name));
        }
    }
    // `min` is the minute, never milli-`in`; `e` is the erg, never a
    // bare dekao; `Pa` is the pascal, never peta-`a`.
    try testing.expectEqual(UnitGroup.time, resolveUnit("min").?.unit.group);
    try testing.expectEqual(@as(f64, 1), resolveUnit("min").?.scale);
    try testing.expectEqual(UnitGroup.energy, resolveUnit("e").?.unit.group);
    try testing.expectEqual(UnitGroup.pressure, resolveUnit("Pa").?.unit.group);
    // Prefixes stay case-sensitive and binary prefixes stay on the
    // information group — both misuses are `#N/A`, not a guess.
    try testing.expect(resolveUnit("KG") == null);
    try testing.expect(resolveUnit("Mim") == null);
    try testing.expect(resolveUnit("Mibyte") != null);
    // A prefixed square is squared: a square kilometer is (1000 m)².
    try testing.expectEqual(@as(f64, 1e6), resolveUnit("km2").?.scale);
    try testing.expectEqual(@as(f64, 1e9), resolveUnit("km3").?.scale);
}

test "registry: the volatile rows are the three draws, the two clocks and the two references" {
    // Both directions, because either alone passes for the wrong reason:
    // naming them proves they are volatile, counting proves nothing
    // else quietly became so. Every volatile row is a cell the M5a2
    // schedule has to re-key, so the set is not a detail.
    //
    // M4g added the second pair. `TODAY` and `NOW` are volatile for a
    // different reason than `RAND` is — they are stable within a run and
    // change between recalculations, where a draw changes at every
    // callsite — but the schedule treats them the same, which is what
    // this flag is for.
    //
    // M5a2 added a third pair, volatile for a third reason: `INDIRECT`
    // and `OFFSET` name a reference that can move without anything they
    // depend on changing. Neither draws — the flag is not "consumes the
    // RNG", it is "must be recalculated" — and that third reason is
    // exactly why §5.6e needs an outer loop.
    //
    // M7a added `RANDARRAY`, a draw like `RAND` — one per ELEMENT,
    // keyed by §5.6d's element ordinal rather than by callsite alone.
    const expected = [_][]const u8{ "RAND", "RANDBETWEEN", "RANDARRAY", "TODAY", "NOW", "INDIRECT", "OFFSET" };
    for (expected) |name| {
        try testing.expectEqual(Volatility.volatile_fn, lookup(name).?.volatility);
    }
    var volatiles: usize = 0;
    for (&functions) |*f| {
        if (f.volatility != .volatile_fn) continue;
        volatiles += 1;
        var named = false;
        for (expected) |n| {
            if (std.mem.eql(u8, n, f.name)) named = true;
        }
        if (!named) {
            std.debug.print("unexpected volatile row: {s}\n", .{f.name});
            return error.UnexpectedVolatileFunction;
        }
    }
    try testing.expectEqual(expected.len, volatiles);
}

test "registry: liftability follows the coercion classes" {
    // Scalar-class signatures lift over arrays; anything holding a range
    // slot is M7a's decision table, not this row's.
    try testing.expect(lookup("SQRT").?.liftable());
    try testing.expect(lookup("NOT").?.liftable());
    try testing.expect(!lookup("SUM").?.liftable());
    try testing.expect(!lookup("COUNTBLANK").?.liftable());
    try testing.expect(!lookup("IF").?.liftable());
    try testing.expect(!lookup("TRUE").?.liftable());
}

test "registry: the four propagation classes are all represented" {
    var seen = std.EnumSet(value.PropagationClass).empty;
    for (&functions) |*f| seen.insert(f.propagation);
    // `per_element` belongs to the elementwise operators rather than to
    // a named function, so three of the four appear in this table.
    try testing.expect(seen.contains(.propagate));
    try testing.expect(seen.contains(.observe));
    try testing.expect(seen.contains(.per_function_provenance));
    try testing.expectEqual(value.PropagationClass.per_function_provenance, lookup("COUNT").?.propagation);
    try testing.expectEqual(value.PropagationClass.per_function_provenance, lookup("COUNTA").?.propagation);
    try testing.expectEqual(value.PropagationClass.propagate, lookup("SUM").?.propagation);
    try testing.expectEqual(value.PropagationClass.observe, lookup("ISERROR").?.propagation);
}

test "registry: arity and coercion address the same slots at any index" {
    const ifs = lookup("IFS").?;
    // The alternating tail is a two-slot cycle, so slot 4 is a condition
    // again — the property a single `rest` slot could not express.
    try testing.expectEqual(Laziness.eager, ifs.arity.at(0));
    try testing.expectEqual(Laziness.eager, ifs.arity.at(5));
    const choose = lookup("CHOOSE").?;
    try testing.expectEqual(Laziness.eager, choose.arity.at(0));
    try testing.expectEqual(Laziness.lazy, choose.arity.at(1));
    try testing.expectEqual(Laziness.lazy, choose.arity.at(9));
    try testing.expectEqual(CoercionClass.lazy_any, choose.coercion.at(9));
}
