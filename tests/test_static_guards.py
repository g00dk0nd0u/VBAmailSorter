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
        self.check_mutation("src/modOutlookReader.bas", "    JournalCorrectionFolders affected, sourceStoreID, sourceEntryID\n    If Not AcknowledgeManualCorrection",
                            "    If Not AcknowledgeManualCorrection", "correction repair journal must precede acknowledgment")

    def test_other_store_cannot_replay(self):
        self.check_mutation("src/modDataStore.bas",
                            "parts(1) <> sourceStoreID Or parts(2) <> sourceEntryID",
                            "parts(2) <> sourceEntryID",
                            "journal records must match both source Store and source folder")

    def test_same_store_other_source_cannot_replay(self):
        self.check_mutation("src/modDataStore.bas",
                            "parts(1) <> sourceStoreID Or parts(2) <> sourceEntryID",
                            "parts(1) <> sourceStoreID",
                            "journal records must match both source Store and source folder")

    def test_cleanup_cannot_delete_other_sources(self):
        self.check_mutation("src/modDataStore.bas",
                            "If Len(CorrectionRecordDestination(CStr(record), sourceStoreID, sourceEntryID)) = 0 Then retained.Add CStr(record)",
                            "' Drop every record",
                            "journal cleanup must preserve other sources and unknown records")

    def test_legacy_is_not_trusted(self):
        self.check_mutation("src/modDataStore.bas",
                            'lines(0) = "#correction-journal" & vbTab & "2"',
                            'True',
                            "legacy or unknown journal schemas must never establish source identity")

    def test_legacy_cannot_be_discarded_on_write(self):
        self.check_mutation("src/modDataStore.bas",
                            "Then PreserveUnscopedCorrectionJournal journalPath",
                            "Then Kill journalPath",
                            "unscoped journal data must be preserved before scoped writes")

    def test_staging_is_verified_before_replacement(self):
        self.check_mutation("src/modDataStore.bas",
                            'If ReadCorrectionJournalText(path & ".tmp") <> contents',
                            'If False',
                            "journal staging must be read back and validated before promotion")

    def test_current_source_is_never_repair_destination(self):
        self.check_mutation("src/modDataStore.bas",
                            "storeID = sourceStoreID And entryID <> sourceEntryID",
                            "storeID = sourceStoreID",
                            "repair destinations must belong to the source Store and exclude the source folder")

    def test_replay_cannot_read_without_source(self):
        self.check_mutation("src/modOutlookReader.bas",
                            "ReadCorrectionJournal(sourceStoreID, sourceEntryID)",
                            "ReadCorrectionJournal()",
                            "pending replay must read only the active source before scanning and rebuilding")

    def test_finalize_cannot_clear_all_sources(self):
        self.check_mutation("src/modMailSorter.bas",
                            "    ClearCorrectionJournal sourceStoreID, sourceEntryID",
                            "    ClearCorrectionJournal",
                            "ReconcileSuccessfulDestinations: successful save must clear only its source records")


if __name__ == "__main__":
    unittest.main()
