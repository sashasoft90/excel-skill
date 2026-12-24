#!/bin/sh
# Tests install.sh against a local "release" made from an already built binary.
#   sh tests/install.sh <path to excel-skill-cli>
set -eu

built=$(cd "$(dirname "$1")" && pwd)/$(basename "$1")
script=$(cd "$(dirname "$0")/.." && pwd)/install.sh
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT

asset=excel-skill-cli-x86_64-unknown-linux-musl
release=$work/release
target="$work/some dir/bin"
binary=$target/excel-skill-cli
mkdir "$release" "$work/project"
cp "$built" "$release/$asset"
(cd "$release" && sha256sum "$asset" >SHA256SUMS)
export EXCEL_SKILL_BASE_URL="file://$release"
cd "$work/project"

check() {
    description=$1
    shift
    if "$@"; then echo "ok: $description"; else echo "FAILED: $description" >&2; exit 1; fi
}
prints() {
    expected=$1
    shift
    "$@" 2>&1 | grep -qF -- "$expected"
}
refuses() { ! "$@" >/dev/null 2>&1; }
no_leftovers() { [ "$(ls -A "$target")" = excel-skill-cli ]; }

check 'installs' prints 'Installed excel-skill-cli' sh "$script" --dir "$target"
check 'the binary is the released one' cmp "$built" "$binary"
check 'knows when it is up to date' prints 'already up to date' sh "$script" --dir "$target"
check 'installs the skill' prints 'Installed the skill' sh "$script" --dir "$target" --skill
check 'the skill is there' test -f .claude/skills/excel-cli/SKILL.md

printf '#!/bin/sh\necho excel-skill-cli 0.0.1\n' >"$binary"
check 'updates' prints 'Updated excel-skill-cli 0.0.1 -> ' sh "$script" --dir "$target"
check 'the update replaced the binary' cmp "$built" "$binary"

printf '#!/bin/sh\necho old\n' >"$binary"
cp "$binary" "$work/old"
echo damage >>"$release/$asset"
check 'reports a wrong checksum' prints 'checksum mismatch' sh "$script" --dir "$target"
check 'fails on a wrong checksum' refuses sh "$script" --dir "$target"
check 'a refused update keeps the old binary' cmp "$work/old" "$binary"
echo >"$release/SHA256SUMS"
check 'fails without a checksum' refuses sh "$script" --dir "$target"
check 'fails on an unknown option' refuses sh "$script" --nonsense
cp "$built" "$release/$asset"
(cd "$release" && sha256sum "$asset" >SHA256SUMS)
mkdir -p "$work/elsewhere/bin"
check 'a relative folder ignores CDPATH' prints "to $work/project/bin." env CDPATH="$work/elsewhere" sh "$script" --dir bin
check 'leaves no temporary files' no_leftovers
