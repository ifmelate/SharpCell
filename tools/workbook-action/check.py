"""Check changed workbook/case pairs in a Git checkout. No third-party packages."""
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile


def git(*args):
    return subprocess.check_output(["git", *args])


def paths(*args):
    return [Path(os.fsdecode(name)) for name in git(*args).split(b"\0") if name]


def check(base, directory, reports, cli):
    root = Path(directory)
    if root.is_absolute() or ".." in root.parts or not directory:
        raise ValueError("Use a repository-relative models directory")
    if not root.is_dir() or root.is_symlink():
        raise ValueError("Models directory is missing or is a symlink")
    all_files = base == "all" or base == "0" * 40
    if all_files:
        changed = paths("ls-files", "-z")
    else:
        if not re.fullmatch(r"[a-fA-F0-9]{40}", base):
            raise ValueError("Expected a full base commit SHA or all")
        changed = paths("diff", "--no-renames", "--name-only", "-z", base, "HEAD")
    models = set()
    for path in changed:
        if not path.is_relative_to(root):
            continue
        if path.suffix.lower() in (".xlsx", ".xlsm"):
            models.add(path.with_suffix(""))
        elif path.name.endswith(".cases.json"):
            models.add(path.with_name(path.name[:-len(".cases.json")]))
    out = Path(reports)
    out.mkdir(parents=True, exist_ok=False)
    status = 0
    checked = 0
    for stem in sorted(models):
        cases = Path(str(stem) + ".cases.json")
        books = [p for p in stem.parent.iterdir() if p.stem == stem.name and p.suffix.lower() in (".xlsx", ".xlsm")] if stem.parent.exists() else []
        if not books and not cases.exists():
            continue  # The model and its cases were both removed.
        if len(books) != 1 or not cases.is_file():
            print(f"Missing or ambiguous workbook/cases pair for {ascii(str(stem))}", file=sys.stderr)
            status = 2
            continue
        book = books[0]
        if any(p.resolve() != p.absolute() or not p.is_file() for p in (cases, book)):
            raise ValueError("Workbook and cases must be ordinary files within the checkout")
        checked += 1
        prefix = out / f"model-{checked}"
        print(f"Checking {ascii(str(book))} → {prefix.name}", flush=True)

        def run(*args):
            # Keep workbook strings out of workflow commands and public logs.
            result = subprocess.run([*cli, *map(str, args)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return result.returncode if result.returncode in (0, 1) else 2

        code = run("test", book, cases, "--json", prefix.with_suffix(".json"), "--junit", prefix.with_suffix(".xml"))
        status = max(status, code)
        print(("Checks passed", "Expectation mismatch", "Workbook or test error")[code])
        if all_files:
            continue
        ref = f"{base}:{book.as_posix()}"
        if subprocess.run(["git", "cat-file", "-e", ref], stderr=subprocess.DEVNULL).returncode:
            continue  # New workbook.
        if int(git("cat-file", "-s", ref)) > 32 << 20:
            print("Previous workbook exceeds the 32 MiB comparison limit", file=sys.stderr)
            status = 2
            continue
        with tempfile.TemporaryDirectory() as tmp:
            previous = Path(tmp) / "before.xlsx"
            previous.write_bytes(git("cat-file", "blob", ref))
            # Run the base commit's expectations even if the candidate changed the sidecar.
            rule_ref = f"{base}:{cases.as_posix()}"
            if subprocess.run(["git", "cat-file", "-e", rule_ref], stderr=subprocess.DEVNULL).returncode == 0:
                if int(git("cat-file", "-s", rule_ref)) > 256 << 10:
                    print("Previous cases exceed 256 KiB", file=sys.stderr)
                    status = 2
                    continue
                trusted = Path(tmp) / "trusted.cases.json"
                trusted.write_bytes(git("cat-file", "blob", rule_ref))
                review_file = prefix.with_suffix(".review.json")
                review = run("review", previous, book, trusted, "--json", review_file,
                             "--junit", prefix.with_suffix(".review.xml"))
                status = max(status, review)
                if review == 2:
                    print("Baseline review could not complete", file=sys.stderr)
                else:
                    summary = json.loads(review_file.read_text())
                    print(f"Base checks: {summary['regressions']} regressions, {summary['existing']} existing, "
                          f"{summary['fixed']} fixed, {summary['lostFormulas']} formulas removed, "
                          f"{summary['newErrors']} new errors")
            else:
                print("No previous suite. Only current expectations are available.")
            if book not in changed:
                continue
            diff = run("diff", previous, book, "--json", prefix.with_suffix(".diff.json"))
            if diff == 2:
                status = 2
                print("Comparison failed", file=sys.stderr)
            elif diff == 1:
                changes = json.loads(prefix.with_suffix(".diff.json").read_text())["changes"]
                print(f"{len(changes)} changed cells, review the diff report")
    print(f"Checked {checked} workbook(s)")
    return status


if __name__ == "__main__":
    try:
        sys.exit(check(*sys.argv[1:4], sys.argv[4:]))
    except (ValueError, OSError, subprocess.CalledProcessError) as error:
        print(f"Workbook check failed: {ascii(str(error))}", file=sys.stderr)
        sys.exit(2)
