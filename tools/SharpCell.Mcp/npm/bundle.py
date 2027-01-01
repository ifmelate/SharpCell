"""Bundle offline npm packages and the same native binary with trusted demo data."""
import hashlib
import json
from pathlib import Path
import tarfile
import zipfile

out = Path("artifacts/mcp-0.4")
packages = out / "packages"
launcher = packages / "sharpcell-mcp-0.4.0.tgz"
with tarfile.open(launcher) as tar:
    meta = json.load(tar.extractfile("package/package.json"))

for target, digest in meta["binaries"].items():
    name = f"sharpcell-mcp-{target}-{meta['version']}"
    package = packages / (name + ".tgz")
    binary = "SharpCell.Mcp.exe" if target.startswith("win32") else "SharpCell.Mcp"
    with tarfile.open(package) as tar, zipfile.ZipFile(out / (name + ".zip"), "w", zipfile.ZIP_DEFLATED) as archive:
        data = tar.extractfile("package/" + binary).read()
        if hashlib.sha256(data).hexdigest() != digest:
            raise ValueError(f"{target} checksum mismatch")
        entry = zipfile.ZipInfo(binary)
        entry.external_attr = 0o100755 << 16
        archive.writestr(entry, data, compress_type=zipfile.ZIP_DEFLATED)
        for notice in ["LICENSE", "LICENSE-APACHE-2.0", "DOTNET-LICENSE.TXT", "DOTNET-THIRD-PARTY-NOTICES.TXT", "NOTICE", "README.md"]:
            archive.writestr(notice, tar.extractfile("package/" + notice).read())
        archive.write(launcher, "launcher.tgz", zipfile.ZIP_STORED)
        archive.write(package, "platform.tgz", zipfile.ZIP_STORED)
        archive.writestr("package.json", '{"private":true}\n')
        archive.write("tests/corpus/excel/LICENSE-MIT", "IronCalc-LICENSE-MIT")
        for f in ["samples/Pricing/pricing.xlsx", "samples/Pricing/pricing.cases.json", "tests/fixtures/pricing/fixed-rate.xlsx"]:
            archive.write(f, Path(f).name)
    print(name, "verified", flush=True)
