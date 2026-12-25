#!/bin/bash
set -euo pipefail

support="$(cd "$(dirname "$0")" && pwd -P)"
output="${1:?Укажите папку для сборки установщиков Word и Outlook.}"
mkdir -p "$output"
output="$(cd "$output" && pwd -P)"
stage="$(mktemp -d)"
trap 'rm -rf -- "$stage"' EXIT

compiler=("${NIKAS_MCS:-mcs}")
if [ -n "${NIKAS_MONO:-}" ]; then
    compiler=("$NIKAS_MONO" "${NIKAS_MCS:?Укажите путь к mcs.exe.}")
fi
windres="${NIKAS_WINDRES:-x86_64-w64-mingw32-windres}"
compile_flags=(-sdk:4.5 -nologo -langversion:4 -optimize+ -platform:x64)
addin_flags=(-target:library -reference:System.Windows.Forms.dll -reference:Microsoft.CSharp.dll)
common="$support/Common/LinkParser.cs"
word="$support/Word/Source"
outlook="$support/Outlook"

"${compiler[@]}" "${compile_flags[@]}" "${addin_flags[@]}" \
    -out:"$stage/NikaS.WordLinks.dll" "$word/NikaS.WordLinks.cs" "$common"
"${compiler[@]}" "${compile_flags[@]}" "${addin_flags[@]}" \
    -out:"$stage/NikaS.OfficeLinks.dll" "$outlook/NikaS.OfficeLinks.cs" "$common"

(
    cd "$word"
    "$windres" --preprocessor /usr/bin/cpp -O res -i WordSetup.rc -o "$stage/WordSetup.res"
)
(
    cd "$outlook"
    "$windres" --preprocessor /usr/bin/cpp -O res -i Setup.rc -o "$stage/OutlookSetup.res"
)

"${compiler[@]}" "${compile_flags[@]}" -target:winexe -reference:System.Windows.Forms.dll \
    -win32res:"$stage/WordSetup.res" \
    -resource:"$stage/NikaS.WordLinks.dll,NikaS.WordLinks.dll" \
    -out:"$stage/OfficeLink_Word_Setup.exe" "$word/WordSetup.cs"
"${compiler[@]}" "${compile_flags[@]}" -target:exe \
    -win32res:"$stage/OutlookSetup.res" \
    -resource:"$stage/NikaS.OfficeLinks.dll,NikaS.OfficeLinks.dll" \
    -out:"$stage/OfficeLink_Outlook_Setup.exe" "$outlook/Setup.cs"

cp "$stage/OfficeLink_Word_Setup.exe" "$stage/OfficeLink_Outlook_Setup.exe" "$output/"
