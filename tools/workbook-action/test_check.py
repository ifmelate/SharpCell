"""Run against the built CLI using a throwaway local Git repository."""
import os
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
CLI = ROOT / "tools/SharpCell.Cli/bin" / os.environ.get("CONFIGURATION","Debug") / "net10.0/SharpCell.Cli.dll"

class ChangedBooks(unittest.TestCase):
    def test_changes_and_failures(self):
        with tempfile.TemporaryDirectory() as folder:
            def git(*args):
                return subprocess.check_output(["git", "-c", "user.name=Test", "-c", "user.email=test@example.invalid",
                    "-c", "commit.gpgsign=false", *args], cwd=folder).decode().strip()
            def check(base, code):
                reports = Path(folder) / ("reports-" + str(len(list(Path(folder).glob("reports-*")))))
                run = subprocess.run(["python3", str(ROOT / "tools/workbook-action/check.py"), base, "models",
                                      str(reports), "dotnet", str(CLI)], cwd=folder, capture_output=True, text=True)
                self.assertEqual(code, run.returncode, run.stdout + run.stderr)
                return reports
            git("init", "-q")
            models = Path(folder) / "models"
            models.mkdir()
            book = models / "Price $ [1].xlsx"
            cases = book.with_suffix(".cases.json")
            shutil.copyfile(ROOT / "samples/Pricing/pricing.xlsx", book)
            shutil.copyfile(ROOT / "samples/Pricing/pricing.cases.json", cases)
            git("add", "models")
            git("commit", "-qm", "base")
            base = git("rev-parse", "HEAD")
            self.assertEqual([], list(check(base, 0).glob("*.xml")))
            self.assertEqual(1, len(list(check("all", 0).glob("*.xml"))))
            cases.write_text(cases.read_text() + "\n")
            git("commit", "-qam", "cases")
            self.assertEqual(2, len(list(check(base, 0).glob("*.xml"))))
            shutil.copyfile(ROOT / "tests/fixtures/pricing/fixed-rate.xlsx", book)
            git("commit", "-qam", "broken")
            reports = check(base, 1)
            self.assertIn("2200", (reports / "model-1.xml").read_text())
            self.assertIn("D5", next(reports.glob("*.diff.json")).read_text())
            cases.write_text(cases.read_text().replace(": 2640", ": 2200"))
            git("commit", "-qam", "hide regression by changing assertions")
            protected = check(base, 1)
            self.assertNotIn("<failure", (protected / "model-1.xml").read_text())
            self.assertIn("<failure", (protected / "model-1.review.xml").read_text())
            self.assertIn("Specialist rate", next(protected.glob("*.review.json")).read_text())
            cases.unlink()
            git("commit", "-qam", "missing checks")
            check(base, 2)

if __name__ == "__main__":
    unittest.main()
