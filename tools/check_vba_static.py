from __future__ import annotations

import re
import sys
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
TESTS = ROOT / "tests"

errors: list[str] = []


def fail(message: str) -> None:
    errors.append(message)


def read(path: Path) -> str:
    return path.read_text(encoding="utf-8-sig")


def procedure_body(text: str, kind: str, name: str) -> str | None:
    """Return one VBA procedure without depending on indentation or line wrapping."""
    start = re.search(
        rf"(?im)^\s*(?:Public|Private)?\s*{kind}\s+{re.escape(name)}\b", text
    )
    if not start:
        return None
    end = re.search(rf"(?im)^\s*End\s+{kind}\s*$", text[start.end():])
    if not end:
        return None
    return text[start.end():start.end() + end.start()]


source_files = sorted([*SRC.glob("*.bas"), *SRC.glob("*.cls"), *SRC.glob("*.frm")])
test_files = sorted(TESTS.glob("*.bas"))

if not source_files:
    fail("no VBA source files found under src/")

module_names: dict[str, Path] = {}
for path in [*source_files, *test_files]:
    text = read(path)
    if not re.search(r"(?im)^Option Explicit\s*$", text):
        fail(f"{path.relative_to(ROOT)}: missing Option Explicit")

    match = re.search(r'(?im)^Attribute VB_Name\s*=\s*"([^"]+)"\s*$', text)
    if not match:
        fail(f"{path.relative_to(ROOT)}: missing Attribute VB_Name")
        continue
    name = match.group(1).lower()
    if name in module_names:
        fail(
            f"duplicate VB_Name {match.group(1)!r}: "
            f"{module_names[name].relative_to(ROOT)} and {path.relative_to(ROOT)}"
        )
    module_names[name] = path

# Standard modules share a global public procedure namespace. Duplicate public
# procedure names across .bas modules can become ambiguous in Outlook VBA.
public_procedures: dict[str, list[Path]] = defaultdict(list)
proc_re = re.compile(
    r"(?im)^Public\s+(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_][A-Za-z0-9_]*)\b"
)
for path in sorted(SRC.glob("*.bas")):
    for name in proc_re.findall(read(path)):
        public_procedures[name.lower()].append(path)

for name, paths in sorted(public_procedures.items()):
    unique_paths = sorted(set(paths))
    if len(unique_paths) > 1:
        fail(
            f"duplicate public procedure {name!r} across standard modules: "
            + ", ".join(str(p.relative_to(ROOT)) for p in unique_paths)
        )

# Product constraints: metadata only, one narrowly scoped destination form, no external DB/API stack.
for path in source_files:
    text = read(path)
    checks = {
        r"\bHTMLBody\b": "HTMLBody access is forbidden",
        r"\bAttachments\b": "attachment access is forbidden",
        r"\bADODB\b|\bDAO\b": "ADODB/DAO dependency is forbidden",
        r"\bGraph\b|\bOAuth\b": "Graph/OAuth dependency is forbidden",
    }
    for pattern, message in checks.items():
        if re.search(pattern, text, re.IGNORECASE):
            fail(f"{path.relative_to(ROOT)}: {message}")

    # Match Body as an Outlook member/property, not ordinary prose identifiers.
    if re.search(r"\.\s*Body\b|\bBody\s*=", text, re.IGNORECASE):
        fail(f"{path.relative_to(ROOT)}: Body access is forbidden")

if {p.name for p in SRC.glob("*.frm")} != {"frmDestination.frm"}:
    fail("src/: only the destination adjustment UserForm is allowed")
form = read(SRC / "frmDestination.frm")
if re.search(r"\b(?:Application|Session|UserProperties|MoveMailItem|AddMailFeatures)\b|\.Move\b", form, re.I):
    fail("destination form must only return a selection to the adapter")

all_src = "\n".join(read(p) for p in source_files)
for legacy in ("frmMailSorter", "clsRowActionHandler", "clsGroupActionHandler"):
    if legacy.lower() in all_src.lower():
        fail(f"legacy UserForm symbol still referenced: {legacy}")

# Keep brittle Outlook UI/property APIs behind modOutlookAdapter.
mail_sorter = read(SRC / "modMailSorter.bas")
for pattern, label in {
    r"\bUserProperties\b": "UserProperties",
    r"\bUserDefinedProperties\b": "UserDefinedProperties",
    r"\bViewFields\b": "ViewFields",
    r"\bGetItemFromID\b": "GetItemFromID",
    r"\bGetFolderFromID\b": "GetFolderFromID",
    r"\.Move\b": "direct Outlook Move",
}.items():
    if re.search(pattern, mail_sorter, re.IGNORECASE):
        fail(f"src/modMailSorter.bas: {label} must stay behind modOutlookAdapter")

review_logic = read(SRC / "modReviewLogic.bas")
for pattern, label in {
    r"\bApplication\b": "Application",
    r"\bSession\b": "Session",
    r"\bUserProperties\b": "UserProperties",
    r"\bUserDefinedProperties\b": "UserDefinedProperties",
    r"\bViewFields\b": "ViewFields",
    r"\bGetItemFromID\b": "GetItemFromID",
    r"\bGetFolderFromID\b": "GetFolderFromID",
    r"\.Move\b": "Outlook Move",
}.items():
    if re.search(pattern, review_logic, re.IGNORECASE):
        fail(f"src/modReviewLogic.bas: pure review logic must not use {label}")

if not re.search(r"(?im)^Public Function ParseReviewState\b", review_logic):
    fail("src/modReviewLogic.bas: missing review-state schema validation helper")

write_review_match = re.search(
    r"(?is)Private Sub WriteReviewState\b(.*?)^End Sub\s*$", mail_sorter, re.MULTILINE
)
if not write_review_match:
    fail("src/modMailSorter.bas: missing WriteReviewState")
else:
    write_review = write_review_match.group(1)
    if re.search(r'CreateTextFile\s*\(\s*DataPath\s*\(\s*"review\.tsv"', write_review, re.IGNORECASE):
        fail("src/modMailSorter.bas: review.tsv must not be written directly")
    if not re.search(r'CreateTextFile\s*\(\s*DataPath\s*\(\s*"review\.tmp"', write_review, re.IGNORECASE):
        fail("src/modMailSorter.bas: review state must be staged in review.tmp")

read_review_match = re.search(
    r"(?is)Private Function ReadReviewState\b(.*?)^End Function\s*$", mail_sorter, re.MULTILINE
)
if read_review_match and "review.tmp" in read_review_match.group(1).lower():
    fail("src/modMailSorter.bas: review.tmp must never be read as active state")

# Finalize recovery guarantees: completed work clears state, while the fatal
# handler preserves it and attempts best-effort reconciliation after any moves.
finalize_body = procedure_body(mail_sorter, "Sub", "FinalizeMailSorter")
if finalize_body is None:
    fail("src/modMailSorter.bas: missing FinalizeMailSorter")
else:
    failed_label = re.search(r"(?im)^\s*Failed:\s*$", finalize_body)
    if not failed_label:
        fail("src/modMailSorter.bas: FinalizeMailSorter has no fatal handler")
    else:
        normal_finalize = finalize_body[:failed_label.start()]
        fatal_finalize = finalize_body[failed_label.end():]
        if "ClearReviewState" not in normal_finalize:
            fail("src/modMailSorter.bas: completed Finalize must clear review state")
        if "ClearReviewState" in fatal_finalize:
            fail("src/modMailSorter.bas: fatal Finalize must preserve review state")
        if "ShouldReconcilePartialDestinations" not in fatal_finalize or "ReconcileSuccessfulDestinations" not in fatal_finalize:
            fail("src/modMailSorter.bas: fatal Finalize lacks partial-destination reconciliation")
        keep_at = fatal_finalize.find("ShouldKeepFinalizeReviewState")
        reconcile_at = fatal_finalize.find("ShouldReconcilePartialDestinations")
        if keep_at < 0 or reconcile_at < keep_at:
            fail("src/modMailSorter.bas: partial reconciliation must be inside interrupted-move recovery")
        validated_retry_at = fatal_finalize.find("ActiveReviewStateMatches")
        advertise_retry_at = fatal_finalize.find("ShouldAdvertiseFinalizeRetry")
        if validated_retry_at < 0 or advertise_retry_at < validated_retry_at:
            fail("src/modMailSorter.bas: interrupted-move retry must depend on validated active review state")

    partial_policy = procedure_body(review_logic, "Function", "ShouldReconcilePartialDestinations")
    if partial_policy is None or not re.search(r"\bNot\s+moveLoopCompleted\b", partial_policy, re.IGNORECASE):
        fail("src/modReviewLogic.bas: partial reconciliation must require an interrupted move phase")

    active_review_match = procedure_body(mail_sorter, "Function", "ActiveReviewStateMatches")
    if active_review_match is None or "ReadReviewState" not in active_review_match or "ReviewStateMatchesExpected" not in active_review_match:
        fail("src/modMailSorter.bas: active retry state must use validated ReadReviewState identifiers")

    source_item_loops = re.findall(r"(?im)^\s*For\s+index\s*=.*\bsource\.Items\.Count\b", finalize_body)
    if len(source_item_loops) != 1:
        fail("src/modMailSorter.bas: Finalize must process only items still in source.Items")

    ordered_calls = [
        re.search(r"\bMoveMailItem\b", finalize_body, re.IGNORECASE),
        re.search(r"\bAddAffectedDestination\b", finalize_body, re.IGNORECASE),
        re.search(r"\bAppendAcceptedFeedback\b", finalize_body, re.IGNORECASE),
    ]
    if any(call is None for call in ordered_calls) or not (
        ordered_calls[0].start() < ordered_calls[1].start() < ordered_calls[2].start()
    ):
        fail("src/modMailSorter.bas: successful Move must be recorded before feedback persistence")

adapter = read(SRC / "modOutlookAdapter.bas")
for required in (
    "ActiveSourceFolder",
    "GetMailItemByIDs",
    "GetFolderByIDs",
    "WritePredictionProperties",
    "ApplyReviewView",
    "MoveMailItem",
):
    if required not in adapter:
        fail(f"src/modOutlookAdapter.bas: missing adapter entry point {required}")

# Guard important design invariants that are easy to regress accidentally.
reader = read(SRC / "modOutlookReader.bas")
if 'Format$(sinceAt, "ddddd h:nn AMPM")' not in reader:
    fail("src/modOutlookReader.bas: Outlook local-date restriction format changed unexpectedly")
if "[MessageClass] = 'IPM.Note'" in reader:
    fail("src/modOutlookReader.bas: training must filter sortable message classes in VBA")
if len(re.findall(r"\bIsSortableMessageClass\s*\(\s*SafeRow\s*\(\s*row\s*,\s*\"MessageClass\"\s*\)\s*\)", reader, re.IGNORECASE)) != 4:
    fail("src/modOutlookReader.bas: Run, broad training, folder refresh, and correction reconciliation must share IsSortableMessageClass")
if re.search(r"\bApplication\s*\.\s*Session\s*\.\s*GetDefaultFolder\b", reader, re.IGNORECASE):
    fail("src/modOutlookReader.bas: training exclusions must not use the profile default Store")
if not re.search(r"\bsourceStore\s*\.\s*GetDefaultFolder\s*\(", reader, re.IGNORECASE):
    fail("src/modOutlookReader.bas: missing source Store-specific default-folder lookup")
if re.search(r"(?im)^\s*(?:Public|Private)\s+Function\s+MoveMail\b", reader) or re.search(r"\bGetItemFromID\b|\.\s*Move\b", reader, re.IGNORECASE):
    fail("src/modOutlookReader.bas: legacy direct MoveMail implementation must not reappear")
if not re.search(r"\bNow\s*-\s*MS_TRAINING_DAYS\b", reader, re.IGNORECASE):
    fail("src/modOutlookReader.bas: 30-day BuildModel restriction is missing")

constants = read(SRC / "modConstants.bas")
for required in (
    "MS_TRAINING_DAYS As Long = 30",
    "MS_REFRESH_HOURS As Double = 72#",
    "olFlagMarked As Long = 2",
):
    if required not in constants:
        fail(f"src/modConstants.bas: invariant missing: {required}")

# Model recovery must share the full parser/pair/key validation path. A matching
# pair ID by itself is never enough to overwrite or restore a backup.
data_store = read(SRC / "modDataStore.bas")
validated_pair = procedure_body(data_store, "Function", "TryReadValidatedModelPair")
if validated_pair is None:
    fail("src/modDataStore.bas: missing reusable validated model-pair reader")
else:
    for required in ("ReadStatsFile", "ReadFoldersFile", "PairFilesMatch", "ModelFolderKeysResolve"):
        if required not in validated_pair:
            fail(f"src/modDataStore.bas: validated model-pair reader must use {required}")

backup_current = procedure_body(data_store, "Sub", "BackupCurrentModel")
if backup_current is None:
    fail("src/modDataStore.bas: missing BackupCurrentModel")
else:
    if "TryReadValidatedModelPair" not in backup_current:
        fail("src/modDataStore.bas: BackupCurrentModel must require full pair validation")
    if re.search(r"\bPairFilesMatch\b", backup_current, re.IGNORECASE):
        fail("src/modDataStore.bas: pair-ID matching alone must not decide backup eligibility")
    if re.search(
        r'CopyFile[^\r\n]*DataPath\s*\(\s*"(?:model|folders)\.tsv"\s*\)[^\r\n]*DataPath\s*\(\s*"(?:model|folders)\.bak"\s*\)',
        backup_current,
        re.IGNORECASE,
    ):
        fail("src/modDataStore.bas: active files must not overwrite authoritative backups directly")

    staged_paths = set(re.findall(r'DataPath\s*\(\s*"(model|folders)\.bak\.tmp"\s*\)', backup_current, re.IGNORECASE))
    rollback_paths = set(re.findall(r'DataPath\s*\(\s*"(model|folders)\.bak\.old"\s*\)', backup_current, re.IGNORECASE))
    if {name.lower() for name in staged_paths} != {"model", "folders"}:
        fail("src/modDataStore.bas: BackupCurrentModel must stage both backup files")
    if {name.lower() for name in rollback_paths} != {"model", "folders"}:
        fail("src/modDataStore.bas: BackupCurrentModel must preserve both old backup files")

    staged_validation = re.search(
        r'TryReadValidatedModelPair\s*\([^\r\n]*\.bak\.tmp', backup_current, re.IGNORECASE
    )
    authoritative_promotion = re.search(
        r'CopyFile[^\r\n]*\.bak\.tmp[^\r\n]*DataPath\s*\(\s*"(?:model|folders)\.bak"',
        backup_current,
        re.IGNORECASE,
    )
    if staged_validation is None or authoritative_promotion is None or staged_validation.start() > authoritative_promotion.start():
        fail("src/modDataStore.bas: staged pair must be fully validated before promotion")
    if "PromotionFailed:" not in backup_current or "RestoreStagedBackupPair" not in backup_current:
        fail("src/modDataStore.bas: partial backup promotion must restore the old pair")
    failed_handler = re.search(r"(?is)^\s*Failed:\s*(.*)\Z", backup_current, re.MULTILINE)
    if failed_handler is None:
        fail("src/modDataStore.bas: BackupCurrentModel must handle staging/recovery failures")
    elif re.search(r"CleanupBackupWorkFiles\s+True\b", failed_handler.group(1), re.IGNORECASE):
        fail("src/modDataStore.bas: generic failure cleanup must not unconditionally delete the rollback pair")
    if "preserveRollbackPair" not in backup_current or "RollbackPairMustRemain" not in backup_current:
        fail("src/modDataStore.bas: unresolved startup recovery must retain the validated rollback pair")

read_model = procedure_body(data_store, "Function", "ReadModel")
if read_model is None:
    fail("src/modDataStore.bas: missing ReadModel")
else:
    backup_validation = re.search(
        r'TryReadValidatedModelPair\s*\(\s*DataPath\s*\(\s*"model\.bak"\s*\)',
        read_model,
        re.IGNORECASE,
    )
    backup_restore = re.search(r'CopyFile[^\r\n]*"model\.bak"', read_model, re.IGNORECASE)
    if backup_validation is None or backup_restore is None or backup_validation.start() > backup_restore.start():
        fail("src/modDataStore.bas: ReadModel must fully validate backup before restoring it")

restore_backup = procedure_body(data_store, "Sub", "RestoreModelBackup")
if restore_backup is None or "TryReadValidatedModelPair" not in restore_backup:
    fail("src/modDataStore.bas: rollback must reject an invalid backup pair")

restore_staged = procedure_body(data_store, "Function", "RestoreStagedBackupPair")
if restore_staged is None or "TryReadValidatedModelPair" not in restore_staged or "DeleteBackupPair" not in restore_staged:
    fail("src/modDataStore.bas: partial backup promotion recovery must validate or remove the authoritative pair")

# Traverse local calls: prediction and adjustment must never reach the move adapter.
procedures: dict[str, str] = {}
for path in source_files:
    source = read(path)
    for kind, name in re.findall(r"(?im)^\s*(?:Public|Private)?\s*(Sub|Function)\s+(\w+)", source):
        procedures[name.lower()] = procedure_body(source, kind, name) or ""

def reachable(start: str) -> set[str]:
    seen: set[str] = set()
    pending = [start.lower()]
    while pending:
        name = pending.pop()
        if name in seen:
            continue
        seen.add(name)
        body = re.sub(r'"(?:""|[^"])*"|\x27[^\n]*', "", procedures.get(name, ""))
        pending.extend(token.lower() for token in re.findall(r"\b\w+\b", body)
                       if token.lower() in procedures and token.lower() not in seen)
    return seen

for entry in ("RunMailSorter", "ChangeMailSorterDestination"):
    if "movemailitem" in reachable(entry):
        fail(f"{entry}: prediction/adjustment must never reach MoveMailItem")
if {"addmailfeatures", "acknowledgemanualcorrection", "safewritemodel"} & reachable("ChangeMailSorterDestination"):
    fail("manual selection must not commit training")
if "unresolved > 0" in mail_sorter.lower():
    fail("no-candidate mail must not block the whole batch")
if "CountPendingReviewItems(source, batchID)" not in mail_sorter:
    fail("partial Finalize must preserve pending review state")
apply_correction = procedure_body(reader, "Sub", "ApplyCorrectionCandidate") or ""
if apply_correction.find("JournalCorrectionFolders") < 0 or not (apply_correction.find("JournalCorrectionFolders") < apply_correction.find("AcknowledgeManualCorrection")):
    fail("correction repair journal must precede acknowledgment")
for caller in ("RunMailSorter", "ReconcileSuccessfulDestinations"):
    kind = "Sub" if caller == "RunMailSorter" else "Function"
    body = procedure_body(mail_sorter, kind, caller) or ""
    if not (0 <= body.find("SafeWriteModel") < body.find("ClearCorrectionJournal")):
        fail(f"{caller}: repair intent must survive until durable model save")
weight = procedure_body(reader, "Function", "TrainingExampleWeight") or ""
if "Len(signature) > 0" not in weight:
    fail("ordinary history must not match an empty correction signature")
if "AddMailFeatures" in apply_correction:
    fail("correction must replace folder statistics, not add incremental weight")

# Pending repairs belong to a model source (Store + source folder), never just a destination.
for name in ("ReadCorrectionJournal", "JournalCorrectionFolders", "ClearCorrectionJournal"):
    declaration = re.search(rf"(?im)^Public (?:Sub|Function) {name}\(([^\r\n]*)", data_store)
    if declaration is None or not all(f"ByVal {arg} As String" in declaration.group(1)
                                      and f"Optional ByVal {arg}" not in declaration.group(1)
                                      for arg in ("sourceStoreID", "sourceEntryID")):
        fail(f"{name}: both source identity arguments must be mandatory")
record_scope = procedure_body(data_store, "Function", "CorrectionRecordDestination") or ""
if "parts(1) <> sourceStoreID Or parts(2) <> sourceEntryID" not in record_scope:
    fail("journal records must match both source Store and source folder")
if "UBound(parts) <> 3" not in record_scope or "IsCorrectionDestination" not in record_scope:
    fail("journal records must reject malformed, foreign, and self destinations")
destination_scope = procedure_body(data_store, "Function", "IsCorrectionDestination") or ""
if "storeID = sourceStoreID And entryID <> sourceEntryID" not in destination_scope:
    fail("repair destinations must belong to the source Store and exclude the source folder")
parse_lines = procedure_body(data_store, "Function", "CorrectionJournalLines") or ""
if 'lines(0) = "#correction-journal" & vbTab & "2"' not in parse_lines:
    fail("legacy or unknown journal schemas must never establish source identity")
read_journal = procedure_body(data_store, "Function", "ReadCorrectionJournal") or ""
if "CorrectionJournalFolders(ReadCorrectionJournalText(journalPath), sourceStoreID, sourceEntryID)" not in read_journal:
    fail("journal reads must filter the complete source identity")
clear_journal = procedure_body(data_store, "Sub", "ClearCorrectionJournal") or ""
if not all(token in clear_journal for token in (
    "If Not scoped Then Exit Sub",
    "If Len(CorrectionRecordDestination(CStr(record), sourceStoreID, sourceEntryID)) = 0 Then retained.Add CStr(record)",
    "SaveCorrectionJournal journalPath, retained",
)) or re.search(r"\bKill\b", clear_journal, re.I):
    fail("journal cleanup must preserve other sources and unknown records")
write_journal = procedure_body(data_store, "Sub", "JournalCorrectionFolders") or ""
if "PreserveUnscopedCorrectionJournal journalPath" not in write_journal:
    fail("unscoped journal data must be preserved before scoped writes")
if "SaveCorrectionJournal journalPath, lines" not in write_journal or re.search(r"OpenTextFile|CreateTextFile", write_journal, re.I):
    fail("journal writes must use staged replacement")
stage_journal = procedure_body(data_store, "Sub", "SaveCorrectionJournal") or ""
verify_at = stage_journal.find('If ReadCorrectionJournalText(path & ".tmp") <> contents')
promote_at = stage_journal.find('Name path & ".tmp" As path')
if not (0 <= verify_at < promote_at) or 'If Not scoped Or checked.Count <> lines.Count' not in stage_journal:
    fail("journal staging must be read back and validated before promotion")
if 'If previousMoved And Not promoted Then Name path & ".previous" As path' not in stage_journal:
    fail("failed journal promotion must restore prior records")
pending_replay = procedure_body(reader, "Function", "ReconcilePendingCorrections") or ""
if pending_replay.count("ReadCorrectionJournal(sourceStoreID, sourceEntryID)") != 2:
    fail("pending replay must read only the active source before scanning and rebuilding")
for kind, name, call in (
    ("Function", "ReconcileManualCorrections", "ReconcilePendingCorrections(stats, folders, learnedCount, sourceFolder.StoreID, sourceFolder.EntryID)"),
    ("Sub", "ApplyCorrectionCandidate", "JournalCorrectionFolders affected, sourceStoreID, sourceEntryID"),
    ("Function", "ConfirmFinalizedCorrection", "JournalCorrectionFolders pending, sourceStoreID, sourceEntryID"),
):
    if call not in (procedure_body(reader, kind, name) or ""):
        fail(f"{name}: correction source identity must reach the journal")
for kind, name, call in (
    ("Sub", "RunMailSorter", "ClearCorrectionJournal source.StoreID, source.EntryID"),
    ("Function", "ReconcileSuccessfulDestinations", "ClearCorrectionJournal sourceStoreID, sourceEntryID"),
):
    if call not in (procedure_body(mail_sorter, kind, name) or ""):
        fail(f"{name}: successful save must clear only its source records")
finalize_learning = procedure_body(mail_sorter, "Function", "ReconcileSuccessfulDestinations") or ""
model_scope_at = finalize_learning.find("If modelStoreID <> sourceStoreID Or modelSourceID <> sourceEntryID Then Exit Function")
replay_at = finalize_learning.find("ReconcilePendingCorrections")
if not (0 <= model_scope_at < replay_at):
    fail("Finalize replay must match the persisted model source")

if errors:
    print("VBA static checks FAILED:")
    for error in errors:
        print(f" - {error}")
    sys.exit(1)

print(f"VBA static checks passed ({len(source_files)} source modules, {len(test_files)} test modules).")
