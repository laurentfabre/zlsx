"""Validate the complete release set before publication or tap promotion."""
import argparse
import hashlib
from pathlib import Path
import re
import struct
import sys
import tarfile
import zipfile

UNIX = ("aarch64-apple-darwin", "x86_64-apple-darwin", "aarch64-linux-musl", "x86_64-linux-musl")
WHEELS = ("macosx_15_0_arm64", "macosx_15_0_x86_64", "manylinux_2_28_x86_64",
          "manylinux_2_28_aarch64", "win_amd64")


def require(ok, message):
    if not ok:
        raise ValueError(message)


def check_mach(data, arm, maximum=(15, 0)):
    # The release ships thin 64-bit little-endian Mach-O binaries.
    magic, cpu, _, _, count, size, _, _ = struct.unpack_from("<8I", data)
    require(magic == 0xfeedfacf and cpu == (0x100000c if arm else 0x1000007), "wrong Mach-O architecture")
    pos, end = 32, 32 + size
    require(end <= len(data), "truncated load commands")
    seen = False
    for _ in range(count):
        require(pos + 8 <= end, "missing load command")
        cmd, length = struct.unpack_from("<II", data, pos)
        require(length >= 8 and pos + length <= end, "invalid load command")
        if cmd == 0x32:
            require(length >= 24 and not seen, "invalid LC_BUILD_VERSION")
            platform, minimum = struct.unpack_from("<II", data, pos + 8)
            require(platform == 1 and 0 < minimum <= maximum[0] << 16 | maximum[1] << 8,
                    "macOS deployment target exceeds package minimum")
            seen = True
        pos += length
    require(seen and pos == end, "invalid macOS platform metadata")


def verify(directory, version, create=False):
    require(re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+", version), "expected stable version")
    names = {f"zlsx-{version}-{t}.tar.gz" for t in UNIX}
    names.add(f"zlsx-{version}-x86_64-windows-gnu.zip")
    names.update(f"py_zlsx-{version}-py3-none-{t}.whl" for t in WHEELS)
    sums = directory / "SHA256SUMS"
    expected = names if create else names | {sums.name}
    require({p.name for p in directory.iterdir()} == expected, "unexpected or missing release files")
    hashes = {}
    for name in sorted(names):
        file = directory / name
        require(file.is_file() and not file.is_symlink(), name)
        hashes[name] = hashlib.sha256(file.read_bytes()).hexdigest()
        windows = name.endswith(".zip")
        if name.endswith(".whl"):
            with zipfile.ZipFile(file) as wheel:
                require(wheel.testzip() is None, name)
                lib = "zlsx.dll" if "win_amd64" in name else "libzlsx.dylib" if "macosx" in name else "libzlsx.so"
                require(wheel.getinfo("zlsx/" + lib).file_size > 0, name)
                tag = name.removesuffix(".whl").split("-")[-1]
                tags = wheel.read(f"py_zlsx-{version}.dist-info/WHEEL").decode().splitlines()
                require(f"Tag: py3-none-{tag}" in tags, "wheel tag mismatch")
                if "macosx" in name:
                    check_mach(wheel.read("zlsx/" + lib), "arm64" in name)
                metadata = wheel.read(f"py_zlsx-{version}.dist-info/METADATA").decode()
                require(f"Version: {version}" in metadata.splitlines(), name)
            continue
        if windows:
            with zipfile.ZipFile(file) as archive:
                require(archive.testzip() is None, name)
                files = {f.filename for f in archive.infolist() if f.file_size}
        else:
            with tarfile.open(file) as archive:
                files = {f.name for f in archive if f.isfile() and f.size}
                if "darwin" in name:
                    for part in ("bin/zlsx", "bin/zlsx-extract-images", "lib/libzlsx.dylib"):
                        key = name.removesuffix(".tar.gz") + "/" + part
                        check_mach(archive.extractfile(key).read(), "aarch64" in name)
        root = name.removesuffix(".tar.gz").removesuffix(".zip")
        ext = ".exe" if windows else ""
        for part in ["bin/zlsx"+ext, "bin/zlsx-extract-images"+ext, "include/zlsx.h",
                     "LICENSE", "THIRD_PARTY_NOTICES.md",
                     "lib/zlsx_static.lib" if windows else "lib/libzlsx.a",
                     "lib/zlsx.dll" if windows else "lib/libzlsx.dylib" if "darwin" in name else "lib/libzlsx.so"]:
            require(root+"/"+part in files, name+" missing "+part)
    body = "".join(f"{digest}  {name}\n" for name, digest in hashes.items())
    if create:
        sums.write_text(body)
    else:
        require(sums.read_text() == body, "checksum or manifest mismatch")
    return hashes


def formula(template, version, hashes):
    text, count = re.subn(r'(?m)^  version "[^"]+"$', f'  version "{version}"', template)
    require(count == 1, "formula version")
    for triple in UNIX:
        suffix = triple+".tar.gz"
        digest = hashes[f"zlsx-{version}-{suffix}"]
        pattern = r'(url "https://github.com/laurentfabre/zlsx/releases/download/v#\{version\}/zlsx-#\{version\}-'+re.escape(suffix)+r'"\s+sha256 ")[a-f0-9]{64}"'
        text, count = re.subn(pattern, lambda m: m[1]+digest+'"', text)
        require(count == 1, "missing or duplicated URL for "+triple)
    return text


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("directory", type=Path)
    parser.add_argument("version")
    parser.add_argument("--create", action="store_true")
    parser.add_argument("--formula", type=Path)
    args = parser.parse_args()
    checked = verify(args.directory, args.version, args.create)
    if args.formula:
        sys.stdout.write(formula(args.formula.read_text(), args.version, checked))
