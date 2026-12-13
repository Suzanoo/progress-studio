#!/bin/bash
set -euo pipefail
kit="$(cd "$(dirname "$0")" && pwd)"
if [[ "$(uname -s)" != Darwin || "$(uname -m)" != x86_64 || "$(sysctl -in sysctl.proc_translated || true)" = 1 ]]; then
    echo "This build requires an Intel Mac."; exit 1
fi
if [[ "$(sw_vers -productVersion)" != 12.7.6 ]]; then
    echo "This pilot targets the Monterey 12.7.6 acceptance machine."; exit 1
fi
out="$(mktemp -d "$HOME/Downloads/ProgressStudio-REL2-XXXXXX")"
exec > >(tee "$out/build.log") 2>&1
echo "Build evidence: $out"
cd "$kit"
shasum -a 256 -c SHA256SUMS.txt
py="$(command -v python3.12 || true)"
if [[ -z "$py" ]]; then py=/Library/Frameworks/Python.framework/Versions/3.12/bin/python3.12; fi
if [[ ! -x "$py" ]]; then echo "A local CPython 3.12 with Aqua Tk is required on the builder."; exit 1; fi
"$py" -c 'import platform,sys,tkinter as t; w=t.Tk(); print(sys.version,platform.platform(),w.tk.call("info","patchlevel")); assert sys.version_info[:2]==(3,12) and platform.machine()=="x86_64" and w.tk.call("tk","windowingsystem")=="aqua"; w.destroy()'
"$py" -m venv "$out/build-env"
bp="$out/build-env/bin/python"
unset PYTHONPATH PYTHONHOME
"$bp" -m pip install --no-index --find-links "$kit/wheelhouse" --only-binary=:all: --require-hashes -r "$kit/requirements.lock"
"$bp" -m pip check
"$bp" -m pip freeze --all > "$out/dependencies.txt"
cd "$out"
"$bp" -m PyInstaller --clean --noconfirm --distpath "$out/dist" --workpath "$out/work" "$kit/packaging/macos/ProgressStudio.spec"
mkdir "$out/staging"
ditto "$out/dist/Progress Studio.app" "$out/staging/Progress Studio.app"
ln -s /Applications "$out/staging/Applications"
hdiutil create -volname 'Progress Studio' -srcfolder "$out/staging" -format UDZO "$out/candidate.dmg"
run="$out"
log="$out/build.log"
source_image="$out/candidate.dmg"
resume=0
mounted=0
mount="$run/mounted"
stage="prepare"
finish() {
    rc=$?
    trap - EXIT
    if [[ "$mounted" = 1 ]]; then
        hdiutil detach "$mount" || echo "Detach failed: $mount"
    fi
    if [[ "$rc" != 0 ]]; then
        echo "REL-2 FAIL ($stage). Send $log"
        open -R "$log" || true
    fi
    exit "$rc"
}
trap finish EXIT
trap 'exit 130' INT TERM HUP
cd "$run"
mkdir mounted probe-home
stage="candidate and fixtures"
[[ -f "$source_image" && ! -L "$source_image" && -s "$source_image" ]]
unset PYTHONPATH PYTHONHOME PYTHONOPTIMIZE
(
    cd "$kit"
    shasum -a 256 -c <<'HASHES'
a700a54935c6b343733cb8caadb0be005c9b91270b599efcabde3a926f55c56d  fixtures/msp_n8.xml
92c3a1c57a7a41f38c84ea543e5f9d5b5b2ae153e8262ccd575e03142555fb60  fixtures/p6_n8.xml
HASHES
)
digest() {
    local line
    line="$(shasum -a 256 < "$1")" || return 1
    printf '%s\n' "${line%% *}"
}
before="$(digest "$source_image")"
[[ ${#before} = 64 ]]
echo "Candidate SHA-256 $before"
if [[ "$resume" = 1 ]]; then
    cp "$source_image" candidate.dmg
    cmp "$source_image" candidate.dmg
fi
candidate="$run/candidate.dmg"
stage="DMG checksum"
LC_ALL=C hdiutil verify "$candidate" 2>&1 | tee image-check.txt
if [[ "$resume" = 1 ]]; then
    grep -Ei '^[[:space:]]*verified[[:space:]]+CRC32[[:space:]]+[$]696987DF[[:space:]]*$' image-check.txt
fi
stage="read-only mount"
hdiutil attach -nobrowse -readonly -mountpoint "$mount" "$candidate"
mounted=1
bundle="$mount/Progress Studio.app"
exe="$bundle/Contents/MacOS/ProgressStudio"
stage="signature and version"
codesign --verify --deep --strict "$bundle"
version="$(/usr/libexec/PlistBuddy -c 'Print :CFBundleShortVersionString' "$bundle/Contents/Info.plist")"
[[ "$version" = 2.4.0 && -x "$exe" ]]
echo "Bundle signature and version $version OK"
stage="native inventory"
find "$bundle/Contents" -type f -print0 > files.bin
seen=0
count=0
while IFS= read -r -d '' f; do
    stage="file $f"
    [[ -r "$f" ]]
    kind="$(LC_ALL=C file -b "$f")"
    case "$kind" in
        ""|*"cannot open"*|*"cannot read"*|*"ERROR:"*) exit 1 ;;
        *Mach-O*)
            stage="Intel slice $f"
            lipo "$f" -verify_arch x86_64
            archs="$(lipo "$f" -archs)"
            [[ " $archs " = *" x86_64 "* ]]
            printf '%s: %s\n' "${f#"$bundle/"}" "$archs" >> native-files.txt
            count=$((count+1))
            if [[ "$f" = "$exe" ]]; then seen=1; fi
            ;;
    esac
done < files.bin
stage="native inventory completeness"
[[ "$seen" = 1 && -s native-files.txt ]]
echo "Intel verification passed for $count Mach-O files"
stage="mounted Aqua and workbook proof"
HOME="$run/probe-home" PATH=/usr/bin:/bin:/usr/sbin:/sbin "$exe" --rel2-proof "$kit/fixtures"
echo "Mounted proof passed"
stage="detach"
hdiutil detach "$mount"
mounted=0
stage="final SHA-256"
after="$(digest "$candidate")"
[[ "$before" = "$after" ]]
image="$run/ProgressStudio-2.4.0-macOS-Intel.dmg"
[[ ! -e "$image" && ! -L "$image" ]]
printf '%s  %s\n' "$after" "$image" > installer.sha256
mv "$candidate" "$image"
echo "REL-2 VERIFY PASS"
echo "Installer: $image"
open -R "$image" || echo "Finder reveal unavailable. Use the path above."
