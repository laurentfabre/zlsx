"""Check actual fuzzer activity, including crashes masked by Zig's exit code."""
from pathlib import Path
import re
import sys

ROOTS = set("""xlsx store tokenizer numfmt parser value spill resolved criteria metadata
calc names decode eval sheet_edit table_edit drawing_edit vml_edit
conditional_format_ndjson sheet_props_ndjson""".split())


def verify(text):
    if re.search(r'panic:|^error:|Segmentation fault|terminated with signal|run test failure', text, re.M):
        raise ValueError("fuzz worker failure")
    runs = {}
    for root, initial, final in re.findall(
            r'^Fuzz test: "([a-z_]+)\.test\..*\nRuns: (\d+) -> (\d+)', text, re.M):
        runs[root] = runs.get(root, 0) + int(final) - int(initial)
    missing = ROOTS - {root for root, count in runs.items() if count > 0}
    if missing:
        raise ValueError(f"No fresh executions for {sorted(missing)}")
    return sum(runs.values())


if __name__ == "__main__":
    count = verify(Path(sys.argv[1]).read_text(errors="replace"))
    print(f"Verified {count} new executions across {len(ROOTS)} fuzz roots")
