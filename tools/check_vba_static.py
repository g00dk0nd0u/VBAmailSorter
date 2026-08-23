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


source_files = sorted([*SRC.glob("*.bas"), *SRC.glob("*.cls")])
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

# Product constraints: metadata only, no UserForm architecture, no external DB/API stack.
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

if list(SRC.glob("*.frm")):
    fail("src/: UserForm .frm files are not allowed in the current architecture")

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

if errors:
    print("VBA static checks FAILED:")
    for error in errors:
        print(f" - {error}")
    sys.exit(1)

print(f"VBA static checks passed ({len(source_files)} source modules, {len(test_files)} test modules).")
