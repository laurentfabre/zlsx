#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
expected=$(sed -n 's/^ *\.version = "\([^"]*\)",/\1/p' build.zig.zon)
test -n "$expected"
actual=$("${1:-zig-out/bin/zlsx}" --version)
test "$actual" = "zlsx $expected"
case "$(uname -s)" in
  Darwin|Linux)
    rc=0
    "${1:-zig-out/bin/zlsx}" --version >&- 2>/dev/null || rc=$?
    test "$rc" -eq 5
    ;;
esac
