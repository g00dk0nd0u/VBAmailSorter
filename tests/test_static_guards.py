"""Exercise safety guards with intentionally unsafe VBA mutations (no Outlook needed)."""
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class StaticGuardTests(unittest.TestCase):
    def check_mutation(self, path, before, after, expected):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for name in ("src", "tools", "tests"):
                shutil.copytree(ROOT / name, root / name, ignore=shutil.ignore_patterns("__pycache__"))
            target = root / path
            source = target.read_text()
            self.assertIn(before, source)
            target.write_text(source.replace(before, after, 1))
            result = subprocess.run([sys.executable, str(root / "tools/check_vba_static.py")],
                                    text=True, capture_output=True)
            self.assertNotEqual(result.returncode, 0, result.stdout)
            self.assertIn(expected, result.stdout)

    def test_prediction_cannot_move_indirectly(self):
        self.check_mutation("src/modOutlookAdapter.bas", "    reviewView.Save",
                            "    MoveMailItem source.Items(1), source\n    reviewView.Save",
                            "RunMailSorter: prediction/adjustment must never reach MoveMailItem")

    def test_adjustment_cannot_move(self):
        self.check_mutation("src/modOutlookAdapter.bas",
                            '    effective = EffectiveDestination(',
                            '    MoveMailItem item, item.Parent\n    effective = EffectiveDestination(',
                            "ChangeMailSorterDestination: prediction/adjustment must never reach MoveMailItem")

    def test_empty_signature_cannot_multiply(self):
        self.check_mutation("src/modOutlookReader.bas", "If Len(signature) > 0 And learnedCorrection = signature",
                            "If learnedCorrection = signature", "ordinary history must not match an empty correction signature")

    def test_repair_intent_precedes_marker(self):
        self.check_mutation("src/modOutlookReader.bas", "    JournalCorrectionFolders affected\n    If Not AcknowledgeManualCorrection",
                            "    If Not AcknowledgeManualCorrection", "correction repair journal must precede acknowledgment")


if __name__ == "__main__":
    unittest.main()
