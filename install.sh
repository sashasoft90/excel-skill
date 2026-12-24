#!/bin/sh
# Installs or updates excel-skill-cli on Linux for the current user.
#
#   curl -fsSL https://github.com/sashasoft90/excel-skill/releases/latest/download/install.sh | sh
#
# Options, after `sh -s --` when piped:
#   --skill        also install the AI agent skill into ./.claude/skills
#   --dir <path>   install somewhere other than ~/.local/bin
#
# Downloads the latest release, verifies its SHA256 and puts one static binary in place.
# Needs no root and changes no shell configuration.
set -eu

# Everything is in functions and runs from the last line, so that a download cut short
# does not execute half a script.

asset='excel-skill-cli-x86_64-unknown-linux-musl'
# Overridable so that the script can be tested against files that are not released yet.
base=${EXCEL_SKILL_BASE_URL:-https://github.com/sashasoft90/excel-skill/releases/latest/download}
staging=''

fail() {
    printf 'install.sh: %s\n' "$*" >&2
    exit 1
}

cleanup() {
    [ -z "$staging" ] || rm -rf "$staging"
}

download() {
    if command -v curl >/dev/null 2>&1; then
        curl -fsSL -o "$2" "$1"
    elif command -v wget >/dev/null 2>&1; then
        wget -q -O "$2" "$1"
    else
        fail 'curl or wget is needed.'
    fi || fail "could not download $1"
}

sha256() {
    if command -v sha256sum >/dev/null 2>&1; then
        sha256sum <"$1" | cut -d ' ' -f 1
    elif command -v shasum >/dev/null 2>&1; then
        shasum -a 256 <"$1" | cut -d ' ' -f 1
    else
        fail 'sha256sum or shasum is needed to verify the download.'
    fi
}

main() {
    install_dir=''
    with_skill=''
    while [ $# -gt 0 ]; do
        case $1 in
            --skill) with_skill=1 ;;
            --dir)
                [ $# -ge 2 ] && [ -n "$2" ] || fail '--dir needs a path.'
                install_dir=$2
                shift
                ;;
            *) fail "unknown option: $1" ;;
        esac
        shift
    done
    [ -n "$install_dir" ] || install_dir=${HOME:?HOME is not set}/.local/bin

    system=$(uname -s) machine=$(uname -m)
    [ "$system" = Linux ] || fail "this installs the Linux build, not one for $system. On Windows use install.ps1."
    case $machine in
        x86_64 | amd64) ;;
        *) fail "there is no build for $machine. Build from source with: cargo install --git https://github.com/sashasoft90/excel-skill" ;;
    esac

    mkdir -p "$install_dir" || fail "could not create $install_dir"
    install_dir=$(CDPATH='' cd -- "$install_dir" && pwd)
    binary=$install_dir/excel-skill-cli
    [ ! -d "$binary" ] || fail "$binary is a directory."

    # Next to the target: the final rename is then atomic, and works while the old
    # binary is running.
    trap cleanup EXIT
    trap 'exit 1' HUP INT PIPE TERM
    staging=$(mktemp -d "$install_dir/.excel-skill-cli.XXXXXX") || fail "could not write to $install_dir"

    download "$base/SHA256SUMS" "$staging/SHA256SUMS"
    expected=$(tr -d '\r' <"$staging/SHA256SUMS" | awk -v name="$asset" '$2 == name { print $1; exit }')
    [ -n "$expected" ] || fail "SHA256SUMS has no entry for $asset."

    if [ -x "$binary" ] && [ "$(sha256 "$binary")" = "$expected" ]; then
        echo "$("$binary" --version) is already up to date."
    else
        previous=''
        [ ! -x "$binary" ] || previous=$("$binary" --version 2>/dev/null) || previous=''

        echo "Downloading $asset..."
        download "$base/$asset" "$staging/excel-skill-cli"
        actual=$(sha256 "$staging/excel-skill-cli")
        [ "$actual" = "$expected" ] || fail "checksum mismatch for $asset: expected $expected, got $actual."

        chmod 755 "$staging/excel-skill-cli"
        version=$("$staging/excel-skill-cli" --version) || fail 'the downloaded binary does not run here.'
        mv -f "$staging/excel-skill-cli" "$binary"
        if [ -n "$previous" ]; then
            echo "Updated $previous -> ${version#* }."
        else
            echo "Installed $version to $install_dir."
        fi
    fi

    # The binary carries the skill, so the copy always matches the installed version.
    if [ -n "$with_skill" ]; then
        "$binary" skill
    else
        echo 'To give an AI coding agent the skill for this tool:'
        echo '  excel-skill-cli skill            (this project)'
        echo '  excel-skill-cli skill --global   (every project)'
    fi

    case :${PATH:-}: in
        *:"$install_dir":*) ;;
        *)
            echo "$install_dir is not on your PATH. Add this line to your shell profile:"
            echo "  export PATH=\"$install_dir:\$PATH\""
            ;;
    esac
    echo 'Export works here without Excel. import-vba needs Windows with Microsoft Excel.'
}

main "$@"
