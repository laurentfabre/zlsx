"""Run only on this workflow's own build artifacts in a clean runner."""
from importlib.metadata import version
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

import zlsx
import zlsx._ffi as ffi

directory = Path(sys.argv[1])
expected = sys.argv[2]
assert version("py-zlsx") == expected
assert ffi.lib.zlsx_version_string().decode().removeprefix("v") == expected
archive, = [p for p in directory.iterdir() if p.name.endswith((".tar.gz", ".zip"))]
with tempfile.TemporaryDirectory() as tmp:
    shutil.unpack_archive(archive, tmp)
    exe, = Path(tmp).glob("*/bin/zlsx.exe" if sys.platform == "win32" else "*/bin/zlsx")
    exe.chmod(0o755)
    assert subprocess.check_output([exe, "--version"], text=True).strip() == "zlsx " + expected
    path = str(Path(tmp) / "smoke.xlsx")
    with zlsx.write(path) as book:
        book.add_sheet("Data").write_row([42])
    with zlsx.open(path) as book:
        assert book.sheets == ["Data"]
    assert '"v":42' in subprocess.check_output([exe, "rows", path], text=True)
    if sys.platform != "win32":
        root = exe.parents[1]
        smoke = Path(tmp) / "abi"
        subprocess.run(["cc", "-std=c11", "-I", root / "include", "scripts/ci/native_abi.c",
                        root / "lib/libzlsx.a", "-lm", "-o", smoke], check=True)
        subprocess.run([smoke, expected], check=True)
