#!/usr/bin/env bash
# Verify all GitHub assets before opening a formula-only tap PR.
set -euo pipefail
cd "$(dirname "$0")/.."
version=$(awk -F'"' '/^[[:space:]]*\.version = /{print $2;exit}' build.zig.zon)
dry=false
for arg in "$@"; do
  case "$arg" in
    --dry-run) dry=true ;;
    "$version") ;;
    *) echo "Expected $version or --dry-run" >&2; exit 2 ;;
  esac
done
[[ "$version" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]]
repo=laurentfabre/zlsx
tap=laurentfabre/homebrew-zlsx
tag="v$version"
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT
[[ "$(gh release view --repo "$repo" --json tagName --jq .tagName)" == "$tag" ]]
gh release download "$tag" --repo "$repo" -D "$work/assets"
python3 scripts/ci/release_assets.py "$work/assets" "$version" --formula packaging/homebrew/zlsx.rb > "$work/zlsx.rb"
ruby -c "$work/zlsx.rb"
if $dry; then
  cat "$work/zlsx.rb"
  exit 0
fi
git clone --quiet --depth=1 "https://github.com/$tap.git" "$work/tap"
cd "$work/tap"
branch="release/zlsx-$version"
git switch -c "$branch"
cp "$work/zlsx.rb" Formula/zlsx.rb
git add Formula/zlsx.rb
if git diff --cached --quiet; then exit 0; fi
git commit -m "Update zlsx to $version" -m "Verify the complete release inventory and bind each platform URL to its SHA-256 digest."
git push -u origin "$branch"
gh pr create -R "$tap" --head "$branch" --base main --title "Update zlsx to $version" --body "Promote the verified archives from https://github.com/$repo/releases/tag/$tag."
