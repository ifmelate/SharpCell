#!/usr/bin/env bash
# From the repository root. Produces local artifacts only.
set -euo pipefail
out="$PWD/artifacts/mcp-0.4"
mkdir -p "$out"
dotnet restore tools/SharpCell.Mcp --locked-mode -p:NuGetAuditMode=all -p:NuGetAuditLevel=low
for rid in osx-arm64 linux-x64 win-x64 osx-x64 linux-arm64; do
  dotnet publish tools/SharpCell.Mcp -c Release -f net10.0 -r "$rid" --self-contained true -m:1 \
    -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true \
    -p:UseSharedCompilation=false -p:DebugType=None -p:NuGetAuditMode=all -p:NuGetAuditLevel=low \
    --artifacts-path "$out/obj" -o "$out/$rid"
done
node tools/SharpCell.Mcp/npm/pack.mjs
python3 tools/SharpCell.Mcp/npm/bundle.py
