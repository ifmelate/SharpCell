#!/usr/bin/env bash
# Run from the SharpCell root, targeting the host runtime.
set -euo pipefail
rid=${1:?Supply the host runtime ID, e.g. osx-arm64}
case "$rid" in osx-arm64|osx-x64|linux-x64|linux-arm64) ;; *) echo "Unsupported runtime" >&2; exit 2 ;; esac
mkdir -p artifacts
work=$(mktemp -d "$PWD/artifacts/preview.XXXXXXXX")
dest="$work/sharpcell-preview"
mkdir -p "$dest/reports" "$dest/skills"
dotnet publish tools/SharpCell.Cli -c Release -f net10.0 -r "$rid" --self-contained true -m:1 \
  -p:PackAsTool=false -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true \
  -p:EnableCompressionInSingleFile=true -p:UseSharedCompilation=false -p:DebugType=None \
  --artifacts-path "$PWD/artifacts/publish-obj" -o "$PWD/artifacts/cli-$rid"
cp "artifacts/cli-$rid/SharpCell.Cli" "$dest/sharpcell"
cp samples/Pricing/{README.md,pricing.xlsx,pricing.cases.json,pricing.mapping.json,Quote.g.cs} "$dest/"
cp tests/fixtures/pricing/fixed-rate.xlsx LICENSE "$dest/"
cp tests/corpus/excel/LICENSE-MIT "$dest/IronCalc-LICENSE-MIT"
cmp .agents/skills/sharpcell/SKILL.md .claude/skills/sharpcell/SKILL.md
cp -R .agents/skills/sharpcell "$dest/skills/"
cd "$dest"
./sharpcell test pricing.xlsx pricing.cases.json --json reports/tests.json --junit reports/tests.xml
expect_change() {
  local code=0
  ./sharpcell "$@" || code=$?
  test "$code" = 1
}
expect_change test fixed-rate.xlsx pricing.cases.json --json reports/regression.json --junit reports/regression.xml
expect_change diff pricing.xlsx fixed-rate.xlsx --json reports/changes.json
./sharpcell explain fixed-rate.xlsx 'Quote!D5' --steps --json reports/trace.json
./sharpcell generate pricing.xlsx pricing.mapping.json "$work/Quote.g.cs"
cmp Quote.g.cs "$work/Quote.g.cs"
cd "$work"
zip -qr "sharpcell-$rid.zip" sharpcell-preview
mv "sharpcell-$rid.zip" ../
echo "Created artifacts/sharpcell-$rid.zip"
