"""Power BI PBIP Thin Report Batch Migration Utility.

Engine-agnostic migrator for Power BI thin reports (reports connected live to a
shared semantic model). Works identically whether the parent semantic model was
migrated Synapse -> Synapse or Synapse -> Databricks.

How it works:
  1. Reads the authoritative semantic column rename map (Table.OldCol -> Table.NewCol)
     from the parent semantic model's post-migration `Metadata Log.xlsx`
     (`Semantic & Report Changes` tab, Change Type == "TMDL column declaration")
     or an optional JSON rename manifest.
  2. Discovers all thin-report folders under `ROOT_FOLDER` (skipping any thick
     reports that contain a `.SemanticModel` folder).
  3. Updates PBIR and PBIR-Legacy `.Report` JSON files (visuals, pages, filters,
     bookmarks, selector metadata, and stringified nested JSON) plus report-level
     DAX measures in `reportExtensions.json`. Leaves `definition.pbir` untouched
     because the parent semantic model is overwritten in place.
  4. Writes a Nifffler-compatible `Migration/Metadata Log.xlsx` (and timestamped
     ZIP backup in `Migration/Backups/` on live runs) inside each report folder,
     plus a root-level `Thin Report Batch Summary.xlsx` rollup.

Edit only ROOT_FOLDER and DRY_RUN in USER SETTINGS.

Stages:
  DRY_RUN = True:  Full dry-run preview; validates all JSON & DAX rewrites and
                   writes per-report logs + batch summary without editing PBIP files.
  DRY_RUN = False: Creates per-report ZIP backups, applies verified atomic writes,
                   and refreshes per-report logs + batch summary.
"""
from __future__ import annotations

# =============================================================================
# USER SETTINGS - EDIT ONLY THESE VALUES
# =============================================================================
ROOT_FOLDER = r"C:\Your\Thin Reports Root Folder"
DRY_RUN = True
CREATE_BACKUP = True       # Creates Migration/Backups/*.zip before live writes
PARENT_LOG_FILE = ""       # Optional override; blank = auto-detect in ROOT_FOLDER
# =============================================================================

import hashlib
import json
import os
import re
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

LOG_NAME = "Metadata Log.xlsx"
BATCH_SUMMARY_NAME = "Thin Report Batch Summary.xlsx"

DARK_BLUE = "1F4E78"
WHITE = "FFFFFF"
LIGHT_BLUE = "D9EAF7"
SOFT_GREEN = "E2EFDA"
SOFT_AMBER = "FFF2CC"
SOFT_RED = "FCE4D6"
THIN_GRAY = Side(style="thin", color="D9E1F2")

REPORT_LOG_SHEETS = {
    "Run Summary": ["Item", "Value"],
    "Rename Plan Applied": [
        "Semantic Table", "Old Column Name", "New Column Name", "Source",
    ],
    "Files Processed": [
        "Run Timestamp", "Input File", "Input Path", "File Type", "Classification",
        "Relevant Mapping Found", "Changed", "Action", "Write Status", "Message",
        "Input SHA-256", "Generated SHA-256",
    ],
    "Semantic & Report Changes": [
        "Input File", "Layer", "Object", "Change Type",
        "Old Value", "New Value", "Occurrences", "Result",
    ],
    "Warnings & Manual Review": [
        "Input File", "Warning Code", "Category", "Object", "Warning",
        "Impact", "Recommended Review",
    ],
    "Errors": [
        "Input File", "Stage", "Error Code", "Error Message",
        "Existing Content Preserved", "Processing Continued",
    ],
}

BATCH_SUMMARY_SHEETS = {
    "Batch Summary": ["Item", "Value"],
    "Report Breakdown": [
        "Report Name", "Report Folder", "Report Type", "PBIP Format",
        "Files Scanned", "Files Changed", "JSON Binding Changes",
        "Report-Level DAX Changes", "Warnings", "Errors",
        "Backup Path", "Status", "Report Log Path",
    ],
    "All Changes": [
        "Report Name", "Input File", "Layer", "Object", "Change Type",
        "Old Value", "New Value", "Occurrences", "Result",
    ],
    "Warnings & Errors": [
        "Report Name", "Severity", "Input File", "Code", "Stage / Category",
        "Object", "Message",
    ],
}

DAX_ITERATOR_FUNCTIONS = {
    fn.casefold() for fn in {
        "sumx", "averagex", "minx", "maxx", "countx", "countax",
        "filter", "addcolumns", "selectcolumns", "summarize", "summarizecolumns",
        "generate", "generateall", "rankx", "concatenatex", "productx",
        "medianx", "percentilex.inc", "percentilex.exc", "stdevx.p", "stdevx.s",
        "varx.p", "varx.s", "topn", "sample", "groupby",
    }
}

EMBEDDED_JSON_KEYS = ("config", "filters", "dataTransforms", "query", "explorationState")


# =============================================================================
# DATA STRUCTURES & RUNTIME SETTINGS
# =============================================================================
@dataclass
class ThinReportPaths:
    report_root: Path
    migration: Path
    pbip_dir: Path
    report_dir: Path | None
    has_semantic_model: bool
    pbip_format: str = "Unknown"


@dataclass
class ParentRenameContext:
    source_path: Path
    rename_plan: dict[str, dict[str, tuple[str, str]]] = field(default_factory=dict)
    table_display_names: dict[str, str] = field(default_factory=dict)
    parent_was_dry_run: bool = False
    parent_error_count: int = 0
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


def clean(value) -> str:
    return "" if value is None else str(value).strip()


def norm(value: str) -> str:
    return re.sub(r"\s+", " ", clean(value)).casefold()


def sha(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def read_text(path: Path) -> str:
    for enc in ("utf-8-sig", "utf-16", "utf-8"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeError:
            pass
    return path.read_text(errors="replace")


def atomic_write(path: Path, text: str) -> None:
    temp = path.with_suffix(path.suffix + ".tmp")
    temp.write_text(text, encoding="utf-8")
    temp.replace(path)


def verified_atomic_write(path: Path, text: str) -> tuple[bool, str]:
    atomic_write(path, text)
    actual = read_text(path)
    if actual != text:
        return False, f"Post-write content verification failed for {path.name}"
    if sha(actual) != sha(text):
        return False, f"Post-write SHA-256 verification failed for {path.name}"
    return True, ""


def _env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    val = raw.strip().casefold()
    if val in {"1", "true", "yes", "y", "on"}:
        return True
    if val in {"0", "false", "no", "n", "off"}:
        return False
    raise ValueError(f"{name} must be true/false or 1/0; received: {raw!r}")


def apply_runtime_settings() -> None:
    global ROOT_FOLDER, DRY_RUN, CREATE_BACKUP, PARENT_LOG_FILE
    root_override = os.getenv("PBI_MIGRATOR_ROOT_FOLDER")
    if root_override and root_override.strip():
        ROOT_FOLDER = root_override.strip()
    DRY_RUN = _env_bool("PBI_MIGRATOR_DRY_RUN", DRY_RUN)
    CREATE_BACKUP = _env_bool("PBI_MIGRATOR_CREATE_BACKUP", CREATE_BACKUP)
    log_override = os.getenv("PBI_MIGRATOR_PARENT_LOG_FILE")
    if log_override and log_override.strip():
        PARENT_LOG_FILE = log_override.strip()


def validate_runtime_settings() -> None:
    if not clean(ROOT_FOLDER):
        raise ValueError("ROOT_FOLDER is blank. Set USER SETTINGS or PBI_MIGRATOR_ROOT_FOLDER.")
    if ROOT_FOLDER.replace("/", "\\").casefold() == r"c:\your\thin reports root folder".casefold():
        raise ValueError("ROOT_FOLDER still contains the template placeholder.")


# =============================================================================
# PARENT METADATA LOG & RENAME PLAN DISCOVERY
# =============================================================================
def locate_parent_log(batch_root: Path) -> Path:
    """Locate the parent semantic model's Metadata Log.xlsx (or optional JSON manifest)."""
    if clean(PARENT_LOG_FILE):
        explicit = Path(PARENT_LOG_FILE).expanduser().resolve()
        if not explicit.is_file():
            raise FileNotFoundError(f"PARENT_LOG_FILE does not exist: {explicit}")
        return explicit

    preferred_names = (
        "Metadata Log.xlsx",
        "Migration Log.xlsx",
        "Migration log.xlsx",
        "semantic_rename_manifest.json",
    )
    search_dirs = [batch_root]
    if (batch_root / "Migration").is_dir():
        search_dirs.append(batch_root / "Migration")

    for directory in search_dirs:
        for name in preferred_names:
            for item in directory.iterdir():
                if item.is_file() and item.name.casefold() == name.casefold():
                    return item

    # Fallback: single non-summary .xlsx file directly inside ROOT_FOLDER
    xlsx_candidates = [
        p for p in sorted(batch_root.glob("*.xlsx"))
        if not p.name.startswith("~$")
        and p.name.casefold() != BATCH_SUMMARY_NAME.casefold()
        and p.name.casefold() != "mapping template.xlsx"
    ]
    if len(xlsx_candidates) == 1:
        return xlsx_candidates[0]
    if len(xlsx_candidates) > 1:
        names = ", ".join(p.name for p in xlsx_candidates)
        raise ValueError(
            f"Multiple .xlsx files found in {batch_root} ({names}). "
            "Name the parent log 'Metadata Log.xlsx' or set PARENT_LOG_FILE."
        )
    raise FileNotFoundError(
        f"Parent semantic model Metadata Log.xlsx not found in {batch_root}. "
        "Place the parent model's Metadata Log.xlsx in ROOT_FOLDER or set PARENT_LOG_FILE."
    )


def load_parent_rename_plan(parent_path: Path) -> ParentRenameContext:
    """Parse Table -> {old_col_norm: (OldCol, NewCol)} from Metadata Log.xlsx or JSON manifest."""
    ctx = ParentRenameContext(source_path=parent_path)
    if parent_path.suffix.casefold() == ".json":
        try:
            data = json.loads(read_text(parent_path))
        except Exception as exc:
            ctx.errors.append(f"PARENT_MANIFEST_PARSE_FAILED: {exc}")
            return ctx
        tables_obj = data.get("tables", data) if isinstance(data, dict) else {}
        if not isinstance(tables_obj, dict):
            ctx.errors.append("PARENT_MANIFEST_INVALID: expected a JSON object mapping tables to column renames.")
            return ctx
        for tbl_name, col_map in tables_obj.items():
            if not isinstance(col_map, dict):
                continue
            tbl_key = norm(tbl_name)
            ctx.table_display_names[tbl_key] = clean(tbl_name)
            for old_col, new_col in col_map.items():
                old_c, new_c = clean(old_col), clean(new_col)
                if not old_c or not new_c or norm(old_c) == norm(new_c):
                    continue
                ctx.rename_plan.setdefault(tbl_key, {})[norm(old_c)] = (old_c, new_c)
        return ctx

    wb = load_workbook(parent_path, data_only=True)

    # Check parent Run Summary and Errors tab for advisory warnings
    if "Run Summary" in wb.sheetnames:
        ws_sum = wb["Run Summary"]
        for row in ws_sum.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            item_key = norm(row[0])
            item_val = clean(row[1]) if len(row) > 1 else ""
            if item_key == "pbip files modified" and norm(item_val) == "no":
                ctx.parent_was_dry_run = True

    if "Errors" in wb.sheetnames:
        ws_err = wb["Errors"]
        err_rows = [
            row for row in ws_err.iter_rows(min_row=2, values_only=True)
            if row and any(clean(cell) for cell in row)
        ]
        ctx.parent_error_count = len(err_rows)
        if ctx.parent_error_count:
            ctx.warnings.append(
                f"Parent Metadata Log.xlsx recorded {ctx.parent_error_count} error(s). "
                "Verify the parent semantic model migrated cleanly before publishing thin reports."
            )

    raw_pairs: list[tuple[str, str, str, str]] = []  # (table, old_col, new_col, result)

    if "Semantic & Report Changes" in wb.sheetnames:
        ws = wb["Semantic & Report Changes"]
        headers = {norm(c.value): idx for idx, c in enumerate(ws[1]) if clean(c.value)}
        req = ("object", "change type", "old value", "new value")
        if all(k in headers for k in req):
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row:
                    continue
                ctype = clean(row[headers["change type"]])
                if norm(ctype) != "tmdl column declaration":
                    continue
                tbl = clean(row[headers["object"]])
                old_c = clean(row[headers["old value"]])
                new_c = clean(row[headers["new value"]])
                res = clean(row[headers["result"]]) if "result" in headers else ""
                if tbl and old_c and new_c and norm(old_c) != norm(new_c):
                    raw_pairs.append((tbl, old_c, new_c, res))

    # Fallback: Column Changes tab with Model Name Changed == "Yes"
    if not raw_pairs and "Column Changes" in wb.sheetnames:
        ws = wb["Column Changes"]
        headers = {norm(c.value): idx for idx, c in enumerate(ws[1]) if clean(c.value)}
        if all(k in headers for k in ("model table", "old source column", "new source column", "model name changed")):
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row:
                    continue
                if norm(row[headers["model name changed"]]) != "yes":
                    continue
                tbl = clean(row[headers["model table"]])
                old_c = clean(row[headers["old source column"]])
                new_c = clean(row[headers["new source column"]])
                res = clean(row[headers["result"]]) if "result" in headers else ""
                if tbl and old_c and new_c and norm(old_c) != norm(new_c):
                    raw_pairs.append((tbl, old_c, new_c, res))

    if raw_pairs and all(norm(r[3]) == "proposed" for r in raw_pairs if r[3]):
        ctx.parent_was_dry_run = True

    if ctx.parent_was_dry_run:
        ctx.warnings.append(
            "Parent Metadata Log.xlsx appears to be from a DRY_RUN preview (not a live run). "
            "Ensure the parent semantic model is migrated live and published before deploying thin reports."
        )

    # Deduplicate and check for conflicting targets on the same (table, old_col)
    seen_targets: dict[tuple[str, str], set[str]] = {}
    for tbl, old_c, new_c, _res in raw_pairs:
        tbl_key, col_key = norm(tbl), norm(old_c)
        ctx.table_display_names.setdefault(tbl_key, tbl)
        seen_targets.setdefault((tbl_key, col_key), set()).add(norm(new_c))
        ctx.rename_plan.setdefault(tbl_key, {})[col_key] = (old_c, new_c)

    for (tbl_key, col_key), targets in sorted(seen_targets.items()):
        if len(targets) > 1:
            tbl_label = ctx.table_display_names.get(tbl_key, tbl_key)
            ctx.errors.append(
                f"RENAME_PLAN_CONFLICT: Parent log maps {tbl_label}.{col_key} to multiple target names: "
                f"{', '.join(sorted(targets))}"
            )

    wb.close()
    return ctx


# =============================================================================
# THIN REPORT FOLDER DISCOVERY
# =============================================================================
def _find_pbip_dir(report_root: Path) -> Path | None:
    """Find the PBIP project subfolder inside a report folder."""
    # 1. Exact standard convention: folder ending in ' Pbip' (case-insensitive)
    pbip_candidates = sorted(
        p for p in report_root.iterdir()
        if p.is_dir() and p.name.casefold().endswith(" pbip")
    )
    if len(pbip_candidates) == 1:
        return pbip_candidates[0]
    if len(pbip_candidates) > 1:
        raise ValueError(
            f"Expected at most one folder ending in ' Pbip' under {report_root}; found {len(pbip_candidates)}"
        )

    # 2. Fallback: folder containing a *.pbip file or *.Report directory
    if list(report_root.glob("*.Report")):
        return report_root
    fallback = sorted(
        p for p in report_root.iterdir()
        if p.is_dir()
        and p.name.casefold() != "migration"
        and (list(p.glob("*.Report")) or list(p.glob("*.pbip")))
    )
    if len(fallback) == 1:
        return fallback[0]
    return None


def _detect_pbip_format(report_dir: Path | None) -> str:
    if not report_dir or not report_dir.is_dir():
        return "Unknown"
    if (report_dir / "definition").is_dir():
        return "PBIR"
    if (report_dir / "report.json").is_file():
        return "PBIR-Legacy"
    return "Unknown"


def discover_thin_reports(batch_root: Path) -> list[ThinReportPaths]:
    """Discover all immediate report folders under ROOT_FOLDER (or single-report fallback)."""
    if not batch_root.is_dir():
        raise FileNotFoundError(f"ROOT_FOLDER does not exist: {batch_root}")

    # Single-report fallback if ROOT_FOLDER itself directly contains a * Pbip folder or *.Report
    direct_pbip = _find_pbip_dir(batch_root)
    if direct_pbip is not None:
        reports = sorted(direct_pbip.glob("*.Report"))
        models = sorted(direct_pbip.glob("*.SemanticModel"))
        report_dir = reports[0] if len(reports) == 1 else None
        return [
            ThinReportPaths(
                report_root=batch_root,
                migration=batch_root / "Migration",
                pbip_dir=direct_pbip,
                report_dir=report_dir,
                has_semantic_model=bool(models),
                pbip_format=_detect_pbip_format(report_dir),
            )
        ]

    discovered: list[ThinReportPaths] = []
    for child in sorted((p for p in batch_root.iterdir() if p.is_dir()), key=lambda p: p.name.casefold()):
        if child.name.casefold() in {"migration", ".git", "__pycache__"}:
            continue
        pbip_dir = _find_pbip_dir(child)
        if pbip_dir is None:
            continue
        reports = sorted(pbip_dir.glob("*.Report"))
        models = sorted(pbip_dir.glob("*.SemanticModel"))
        report_dir = reports[0] if len(reports) == 1 else None
        discovered.append(
            ThinReportPaths(
                report_root=child,
                migration=child / "Migration",
                pbip_dir=pbip_dir,
                report_dir=report_dir,
                has_semantic_model=bool(models),
                pbip_format=_detect_pbip_format(report_dir),
            )
        )
    if not discovered:
        raise ValueError(
            f"No PBIP report folders found under {batch_root}. "
            "Expected immediate subfolders each containing a '* Pbip' folder with a '*.Report' directory."
        )
    return discovered


def discover_thin_report_files(report_dir: Path) -> tuple[list[Path], list[Path]]:
    """Return (report_json_files, report_extension_files) inside a *.Report directory."""
    json_files: list[Path] = []
    ext_files: list[Path] = []

    def_dir = report_dir / "definition"
    if def_dir.is_dir():
        for p in sorted(def_dir.rglob("*.json")):
            lname = p.name.casefold()
            if lname == "reportextensions.json":
                ext_files.append(p)
            elif lname in {"visual.json", "page.json", "report.json", "bookmarks.json", "mobilestate.json"} or lname.endswith(".bookmark.json"):
                json_files.append(p)

    # Legacy PBIR-Legacy files at the root of *.Report/
    legacy_report = report_dir / "report.json"
    if legacy_report.is_file() and legacy_report not in json_files:
        json_files.append(legacy_report)
    legacy_mobile = report_dir / "mobileState.json"
    if legacy_mobile.is_file() and legacy_mobile not in json_files:
        json_files.append(legacy_mobile)
    legacy_ext = report_dir / "reportExtensions.json"
    if legacy_ext.is_file() and legacy_ext not in ext_files:
        ext_files.append(legacy_ext)

    return json_files, ext_files


def create_report_backup(report: ThinReportPaths) -> Path:
    """Create a Nifffler-compatible ZIP backup inside <Report Folder>/Migration/Backups/."""
    backup_dir = report.migration / "Backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    zip_path = backup_dir / f"{report.report_root.name}_backup_{stamp}.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in sorted(report.pbip_dir.rglob("*")):
            if item.is_dir():
                continue
            zf.write(item, item.relative_to(report.report_root))
    return zip_path


# =============================================================================
# DAX REWRITER (FOR REPORT-LEVEL MEASURES IN reportExtensions.json)
# =============================================================================
def _dax_parse_first_arg_table(text: str, open_paren_idx: int) -> str:
    i = open_paren_idx + 1
    n = len(text)
    while i < n and text[i].isspace():
        i += 1
    if i >= n:
        return ""
    if text[i] == "'":
        j = i + 1
        while j < n:
            if text[j] == "'":
                if j + 1 < n and text[j + 1] == "'":
                    j += 2
                    continue
                name = text[i + 1:j].replace("''", "'")
                k = j + 1
                while k < n and text[k].isspace():
                    k += 1
                if k < n and text[k] == ",":
                    return name
                return ""
            j += 1
        return ""
    m = re.match(r"([A-Za-z_][A-Za-z0-9_]*)\s*,", text[i:])
    if m:
        return m.group(1)
    m_wrap = re.match(
        r"(?i)(?:ALL|ALLSELECTED|ALLEXCEPT|VALUES|DISTINCT|FILTER)\s*\(\s*(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_]*))",
        text[i:],
    )
    if m_wrap:
        return m_wrap.group(1).replace("''", "'") if m_wrap.group(1) else m_wrap.group(2)
    return ""


def rewrite_dax_expression(
    dax: str,
    rename_plan: dict[str, dict[str, tuple[str, str]]],
    current_table: str = "",
    table_measures: dict[str, set[str]] | None = None,
):
    """Lexer-aware DAX column rewriter (strings, comments, qualified, iterator-scoped unqualified)."""
    if not dax or not rename_plan:
        return dax, [], []

    measures_by_table = table_measures or {}
    out = []
    changes = []
    warnings = []
    i = 0
    n = len(dax)
    paren_depth = 0
    iterator_stack: list[tuple[int, str]] = []

    def _active_row_table() -> str:
        return iterator_stack[-1][1] if iterator_stack else current_table

    def _encode_bracket(col: str) -> str:
        return "[" + col.replace("]", "]]") + "]"

    while i < n:
        ch = dax[i]
        nxt = dax[i + 1] if i + 1 < n else ""

        if (ch == "-" and nxt == "-") or (ch == "/" and nxt == "/"):
            end = dax.find("\n", i + 2)
            end = n if end < 0 else end
            out.append(dax[i:end])
            i = end
            continue

        if ch == "/" and nxt == "*":
            end = dax.find("*/", i + 2)
            end = n if end < 0 else end + 2
            out.append(dax[i:end])
            i = end
            continue

        if ch == '"':
            j = i + 1
            while j < n:
                if dax[j] == '"':
                    if j + 1 < n and dax[j + 1] == '"':
                        j += 2
                        continue
                    j += 1
                    break
                j += 1
            out.append(dax[i:j])
            i = j
            continue

        if ch == "(":
            paren_depth += 1
            out.append(ch)
            i += 1
            continue
        if ch == ")":
            if iterator_stack and iterator_stack[-1][0] == paren_depth:
                iterator_stack.pop()
            paren_depth = max(0, paren_depth - 1)
            out.append(ch)
            i += 1
            continue

        if ch == "'":
            j = i + 1
            while j < n:
                if dax[j] == "'":
                    if j + 1 < n and dax[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            if j < n and dax[j] == "'":
                tbl_token = dax[i:j + 1]
                tbl_name = dax[i + 1:j].replace("''", "'")
                k = j + 1
                while k < n and dax[k] in " \t":
                    k += 1
                if k < n and dax[k] == "[":
                    m_end = k + 1
                    while m_end < n:
                        if dax[m_end] == "]":
                            if m_end + 1 < n and dax[m_end + 1] == "]":
                                m_end += 2
                                continue
                            break
                        m_end += 1
                    if m_end < n and dax[m_end] == "]":
                        col_name = dax[k + 1:m_end].replace("]]", "]")
                        tbl_map = rename_plan.get(norm(tbl_name), {})
                        if norm(col_name) in tbl_map:
                            old_sem, new_sem = tbl_map[norm(col_name)]
                            out.append(tbl_token + dax[j + 1:k] + _encode_bracket(new_sem))
                            changes.append((f"{tbl_name}[{old_sem}]", f"{tbl_name}[{new_sem}]"))
                        else:
                            out.append(dax[i:m_end + 1])
                        i = m_end + 1
                        continue
                out.append(tbl_token)
                i = j + 1
                continue

        if ch.isalpha() or ch == "_":
            j = i + 1
            while j < n and (dax[j].isalnum() or dax[j] in "_."):
                j += 1
            ident = dax[i:j]
            k = j
            while k < n and dax[k] in " \t":
                k += 1
            if k < n and dax[k] == "[":
                m_end = k + 1
                while m_end < n:
                    if dax[m_end] == "]":
                        if m_end + 1 < n and dax[m_end + 1] == "]":
                            m_end += 2
                            continue
                        break
                    m_end += 1
                if m_end < n and dax[m_end] == "]":
                    col_name = dax[k + 1:m_end].replace("]]", "]")
                    tbl_map = rename_plan.get(norm(ident), {})
                    if norm(col_name) in tbl_map:
                        old_sem, new_sem = tbl_map[norm(col_name)]
                        out.append(ident + dax[j:k] + _encode_bracket(new_sem))
                        changes.append((f"{ident}[{old_sem}]", f"{ident}[{new_sem}]"))
                    else:
                        out.append(dax[i:m_end + 1])
                    i = m_end + 1
                    continue
            if k < n and dax[k] == "(" and ident.casefold() in DAX_ITERATOR_FUNCTIONS:
                iter_table = _dax_parse_first_arg_table(dax, k)
                if iter_table:
                    paren_depth += 1
                    iterator_stack.append((paren_depth, iter_table))
                    out.append(dax[i:k + 1])
                    i = k + 1
                    continue
            out.append(ident)
            i = j
            continue

        if ch == "[":
            m_end = i + 1
            while m_end < n:
                if dax[m_end] == "]":
                    if m_end + 1 < n and dax[m_end + 1] == "]":
                        m_end += 2
                        continue
                    break
                m_end += 1
            if m_end < n and dax[m_end] == "]":
                col_name = dax[i + 1:m_end].replace("]]", "]")
                # For report-level measures, only rewrite unqualified [Col] inside an explicit iterator row context!
                active_tbl = iterator_stack[-1][1] if iterator_stack else ""
                tbl_key = norm(active_tbl)
                tbl_map = rename_plan.get(tbl_key, {})
                if tbl_key and norm(col_name) in tbl_map:
                    if norm(col_name) in measures_by_table.get(tbl_key, set()):
                        warnings.append(
                            f"DAX_UNQUALIFIED_MEASURE_SHADOW: [{col_name}] in {active_tbl} "
                            "matches a report-level measure name; left unchanged."
                        )
                    else:
                        old_sem, new_sem = tbl_map[norm(col_name)]
                        out.append(_encode_bracket(new_sem))
                        changes.append((f"[{old_sem}]", f"[{new_sem}]"))
                        i = m_end + 1
                        continue
                out.append(dax[i:m_end + 1])
                i = m_end + 1
                continue

        out.append(ch)
        i += 1

    return "".join(out), changes, sorted(set(warnings))


# =============================================================================
# REPORT JSON & REPORT-LEVEL MEASURE REWRITERS
# =============================================================================
def _rewrite_query_ref_string(value: str, rename_plan: dict[str, dict[str, tuple[str, str]]]):
    """Rewrite Power BI queryRef / selector.metadata strings like 'FactOrders.LocCode' or 'Sum(FactOrders.OrderAmt)'."""
    m = re.match(
        r"^(?P<agg>[A-Za-z_][A-Za-z0-9_]*\()?(?P<table>[^().]+)\.(?P<col>[^().]+)(?P<close>\))?$",
        value,
    )
    if not m:
        return value, None
    raw_tbl, col = m.group("table"), m.group("col")
    unq_tbl = raw_tbl[1:-1].replace("''", "'") if len(raw_tbl) >= 2 and raw_tbl.startswith("'") and raw_tbl.endswith("'") else raw_tbl
    tbl_map = rename_plan.get(norm(unq_tbl), {})
    if norm(col) not in tbl_map:
        return value, None
    old_sem, new_sem = tbl_map[norm(col)]
    rebuilt = f"{m.group('agg') or ''}{raw_tbl}.{new_sem}{m.group('close') or ''}"
    return rebuilt, (f"{unq_tbl}.{old_sem}", f"{unq_tbl}.{new_sem}")


def rewrite_pbi_report_json(
    raw_text: str,
    rename_plan: dict[str, dict[str, tuple[str, str]]],
):
    """Rewrite semantic Column bindings in PBIR JSON or legacy report.json."""
    if not rename_plan or not raw_text.strip():
        return raw_text, [], []
    try:
        data = json.loads(raw_text)
    except Exception as exc:
        return raw_text, [], [f"REPORT_JSON_PARSE_FAILED: {exc}"]

    changes: list[tuple[str, str, str]] = []

    def _walk(node, from_aliases: dict[str, str]):
        if isinstance(node, list):
            for item in node:
                _walk(item, from_aliases)
            return
        if not isinstance(node, dict):
            return

        local_aliases = from_aliases
        if isinstance(node.get("From"), list):
            local_aliases = dict(from_aliases)
            for entry in node["From"]:
                if isinstance(entry, dict) and isinstance(entry.get("Name"), str) and isinstance(entry.get("Entity"), str):
                    local_aliases[entry["Name"]] = entry["Entity"]

        # 1. Direct & From-aliased Column bindings
        if "Column" in node and isinstance(node["Column"], dict):
            col_obj = node["Column"]
            expr = col_obj.get("Expression")
            prop = col_obj.get("Property")
            if isinstance(expr, dict) and isinstance(prop, str):
                src_ref = expr.get("SourceRef")
                if isinstance(src_ref, dict):
                    entity = src_ref.get("Entity") or local_aliases.get(src_ref.get("Source", ""), "")
                    if isinstance(entity, str) and norm(entity) in rename_plan:
                        tbl_map = rename_plan[norm(entity)]
                        if norm(prop) in tbl_map:
                            old_sem, new_sem = tbl_map[norm(prop)]
                            col_obj["Property"] = new_sem
                            changes.append(("Report Column binding", f"{entity}.{old_sem}", f"{entity}.{new_sem}"))

        # 2. queryRef & matching nativeQueryRef
        qref_renamed = None
        if isinstance(node.get("queryRef"), str):
            new_qref, qchange = _rewrite_query_ref_string(node["queryRef"], rename_plan)
            if qchange:
                node["queryRef"] = new_qref
                qref_renamed = qchange
                changes.append(("Report queryRef", qchange[0], qchange[1]))
        if qref_renamed and isinstance(node.get("nativeQueryRef"), str):
            old_col = qref_renamed[0].split(".", 1)[-1]
            new_col = qref_renamed[1].split(".", 1)[-1]
            if norm(node["nativeQueryRef"]) == norm(old_col):
                node["nativeQueryRef"] = new_col
                changes.append(("Report nativeQueryRef", old_col, new_col))

        # 2b. prototypeQuery.Select Name & NativeReferenceName (bookmarks & legacy report.json)
        if ("Column" in node or "Aggregation" in node) and isinstance(node.get("Name"), str):
            new_name, nchange = _rewrite_query_ref_string(node["Name"], rename_plan)
            if nchange:
                node["Name"] = new_name
                changes.append(("Report Select.Name", nchange[0], nchange[1]))
                if isinstance(node.get("NativeReferenceName"), str):
                    old_col = nchange[0].split(".", 1)[-1]
                    new_col = nchange[1].split(".", 1)[-1]
                    if norm(node["NativeReferenceName"]) == norm(old_col):
                        node["NativeReferenceName"] = new_col
                        changes.append(("Report NativeReferenceName", old_col, new_col))

        # 3. Formatting / conditional formatting selector.metadata
        if isinstance(node.get("selector"), dict) and isinstance(node["selector"].get("metadata"), str):
            new_meta, mchange = _rewrite_query_ref_string(node["selector"]["metadata"], rename_plan)
            if mchange:
                node["selector"]["metadata"] = new_meta
                changes.append(("Report selector.metadata", mchange[0], mchange[1]))

        # 4. Stringified nested JSON payloads (legacy report.json & bookmarks)
        for key in EMBEDDED_JSON_KEYS:
            val = node.get(key)
            if isinstance(val, str) and val.lstrip().startswith(("{", "[")):
                try:
                    nested = json.loads(val)
                except Exception:
                    continue
                before_count = len(changes)
                _walk(nested, local_aliases)
                if len(changes) > before_count:
                    node[key] = json.dumps(nested, separators=(",", ":"), ensure_ascii=False)

        for k, v in node.items():
            if k in {"From", "Column"}:
                continue
            if isinstance(v, (dict, list)):
                _walk(v, local_aliases)

    _walk(data, {})
    if not changes:
        return raw_text, [], []

    is_pretty = "\n" in raw_text.strip()
    rendered = (
        json.dumps(data, indent=2, ensure_ascii=False) + "\n"
        if is_pretty
        else json.dumps(data, separators=(",", ":"), ensure_ascii=False)
    )
    try:
        json.loads(rendered)
    except Exception as exc:
        return raw_text, [], [f"REPORT_JSON_VALIDATION_FAILED: {exc}"]
    return rendered, changes, []


def rewrite_report_extensions_json(
    raw_text: str,
    rename_plan: dict[str, dict[str, tuple[str, str]]],
):
    """Rewrite DAX expressions inside report-level measures in reportExtensions.json."""
    if not rename_plan or not raw_text.strip():
        return raw_text, [], [], []
    try:
        data = json.loads(raw_text)
    except Exception as exc:
        return raw_text, [], [], [f"REPORT_EXTENSIONS_PARSE_FAILED: {exc}"]

    entities = data.get("entities") if isinstance(data, dict) else None
    if not isinstance(entities, list):
        return raw_text, [], [], []

    # Collect report-level measure names per entity to guard against measure shadowing
    table_measures: dict[str, set[str]] = {}
    for ent in entities:
        if not isinstance(ent, dict):
            continue
        ent_name = clean(ent.get("name"))
        if not ent_name:
            continue
        m_list = ent.get("measures")
        if isinstance(m_list, list):
            table_measures[norm(ent_name)] = {
                norm(m.get("name")) for m in m_list if isinstance(m, dict) and clean(m.get("name"))
            }

    changes: list[tuple[str, str, str, str]] = []  # (measure_label, change_type, old_ref, new_ref)
    warnings: list[str] = []

    for ent in entities:
        if not isinstance(ent, dict):
            continue
        ent_name = clean(ent.get("name"))
        m_list = ent.get("measures")
        if not isinstance(m_list, list):
            continue
        for measure in m_list:
            if not isinstance(measure, dict) or "expression" not in measure:
                continue
            m_name = clean(measure.get("name")) or "<unnamed measure>"
            expr_val = measure.get("expression")
            is_list = isinstance(expr_val, list)
            if is_list:
                dax_text = "\n".join(str(line) for line in expr_val)
            elif isinstance(expr_val, str):
                dax_text = expr_val
            else:
                continue

            rewritten, dax_changes, dax_warnings = rewrite_dax_expression(
                dax_text, rename_plan, current_table=ent_name, table_measures=table_measures
            )
            warnings.extend(dax_warnings)
            if dax_changes and rewritten != dax_text:
                measure["expression"] = rewritten.splitlines() if is_list else rewritten
                label = f"{ent_name}[{m_name}]" if ent_name else m_name
                for old_ref, new_ref in dax_changes:
                    changes.append((label, "Report-level DAX measure", old_ref, new_ref))

    if not changes:
        return raw_text, [], sorted(set(warnings)), []

    is_pretty = "\n" in raw_text.strip()
    rendered = (
        json.dumps(data, indent=2, ensure_ascii=False) + "\n"
        if is_pretty
        else json.dumps(data, separators=(",", ":"), ensure_ascii=False)
    )
    try:
        json.loads(rendered)
    except Exception as exc:
        return raw_text, [], sorted(set(warnings)), [f"REPORT_EXTENSIONS_VALIDATION_FAILED: {exc}"]
    return rendered, changes, sorted(set(warnings)), []


# =============================================================================
# EXCEL STYLING & WORKBOOK WRITERS
# =============================================================================
def _excel_safe_cell(value):
    if isinstance(value, str) and len(value) > 32700:
        return value[:32680] + "\n... [TRUNCATED]"
    return value


def style_tab(ws, add_table: bool = True) -> None:
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = True
    ws.row_dimensions[1].height = 32
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor=DARK_BLUE)
        cell.font = Font(color=WHITE, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=THIN_GRAY)
    if ws.max_row > 1:
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
    for col in range(1, ws.max_column + 1):
        vals = [len(clean(ws.cell(r, col).value)) for r in range(1, min(ws.max_row, 250) + 1)]
        width = min(max(max(vals or [10]) + 2, 13), 55)
        if clean(ws.cell(1, col).value) in {"Message", "Warning", "Error Message", "Recommended Review", "Input Path", "Backup Path", "Report Log Path"}:
            width = 50
        ws.column_dimensions[get_column_letter(col)].width = width
    if add_table and ws.max_row >= 2 and ws.max_column >= 1:
        ws._tables.clear()
        tname = "Tbl" + re.sub(r"[^A-Za-z0-9]", "", ws.title)[:240]
        tab = Table(displayName=tname, ref=f"A1:{get_column_letter(ws.max_column)}{ws.max_row}")
        tab.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showRowStripes=True, showFirstColumn=False, showLastColumn=False
        )
        ws.add_table(tab)
    elif ws.max_row >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{max(ws.max_row, 1)}"


def write_workbook(path: Path, sheets: dict[str, list[str]], data: dict[str, list[dict]], summary_rows: list[tuple[str, object]], summary_sheet: str) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    for title, headers in sheets.items():
        ws = wb.create_sheet(title)
        ws.append(headers)
        if title == summary_sheet:
            for item, val in summary_rows:
                ws.append([item, _excel_safe_cell(val)])
        else:
            for row in data.get(title, []):
                ws.append([_excel_safe_cell(row.get(h, "")) for h in headers])
        style_tab(ws, add_table=True)
        if title == "Report Breakdown" and ws.max_row > 1:
            status_col = headers.index("Status") + 1
            for r in range(2, ws.max_row + 1):
                val = norm(ws.cell(r, status_col).value)
                fill_color = (
                    SOFT_RED if "fail" in val or "error" in val
                    else SOFT_AMBER if "skip" in val or "warn" in val
                    else SOFT_GREEN if "completed" in val or "preview" in val
                    else ""
                )
                if fill_color:
                    ws.cell(r, status_col).fill = PatternFill("solid", fgColor=fill_color)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


# =============================================================================
# PER-REPORT MIGRATION ENGINE
# =============================================================================
def process_thin_report(
    report: ThinReportPaths,
    parent_ctx: ParentRenameContext,
    write_files: bool,
) -> dict:
    """Process one thin report folder in isolation and write its Migration/Metadata Log.xlsx."""
    report_name = report.report_root.name
    report.migration.mkdir(parents=True, exist_ok=True)
    log_path = report.migration / LOG_NAME
    log = {sheet: [] for sheet in REPORT_LOG_SHEETS}
    status_label = "Applied" if write_files else "Proposed"

    # Record parent-level warnings into each report log so they are visible in Nifffler
    for w in parent_ctx.warnings:
        log["Warnings & Manual Review"].append({
            "Input File": parent_ctx.source_path.name,
            "Warning Code": "PARENT_LOG_ADVISORY",
            "Category": "Parent Handoff",
            "Object": parent_ctx.source_path.name,
            "Warning": w,
            "Impact": "Thin report bindings depend on the published parent semantic model.",
            "Recommended Review": "Confirm the parent semantic model migration was applied and published.",
        })

    # Populate Rename Plan Applied tab
    for tbl_key, col_map in sorted(parent_ctx.rename_plan.items()):
        tbl_display = parent_ctx.table_display_names.get(tbl_key, tbl_key)
        for _col_key, (old_c, new_c) in sorted(col_map.items()):
            log["Rename Plan Applied"].append({
                "Semantic Table": tbl_display,
                "Old Column Name": old_c,
                "New Column Name": new_c,
                "Source": parent_ctx.source_path.name,
            })

    # Guard 1: Skip thick reports (contain .SemanticModel)
    if report.has_semantic_model:
        warn_msg = (
            f"Skipped '{report_name}': contains a .SemanticModel folder (thick report). "
            "Migrate thick reports with pbi_migration_synapse_phase3.py or pbi_migration_databricks_phase3.py."
        )
        log["Warnings & Manual Review"].append({
            "Input File": report.pbip_dir.name,
            "Warning Code": "THICK_REPORT_SKIPPED",
            "Category": "Report Classification",
            "Object": report_name,
            "Warning": warn_msg,
            "Impact": "No files were modified in this folder.",
            "Recommended Review": "Remove thick reports from the thin-report batch folder.",
        })
        summary = [
            ("Report Name", report_name),
            ("Run Timestamp", datetime.now().isoformat(timespec="seconds")),
            ("Execution Mode", "Thin Report Migration (Skipped — Thick Report)"),
            ("Report Type", "Thick Report"),
            ("Parent Metadata Log", str(parent_ctx.source_path)),
            ("Overall Status", "Skipped"),
            ("Run Message", warn_msg),
        ]
        write_workbook(log_path, REPORT_LOG_SHEETS, log, summary, "Run Summary")
        return {
            "report_name": report_name, "report_folder": str(report.report_root),
            "report_type": "Thick Report (Skipped)", "pbip_format": report.pbip_format,
            "files_scanned": 0, "files_changed": 0, "json_changes": 0, "dax_changes": 0,
            "warnings": len(log["Warnings & Manual Review"]), "errors": 0,
            "backup_path": "", "status": "Skipped (Thick Report)", "log_path": str(log_path),
            "changes_rows": [], "warnings_rows": log["Warnings & Manual Review"], "errors_rows": [],
        }

    # Guard 2: Missing *.Report folder
    if report.report_dir is None:
        err_msg = f"No .Report folder found under {report.pbip_dir}."
        log["Errors"].append({
            "Input File": report.pbip_dir.name,
            "Stage": "Discovery",
            "Error Code": "REPORT_FOLDER_MISSING",
            "Error Message": err_msg,
            "Existing Content Preserved": "Yes",
            "Processing Continued": "No",
        })
        summary = [
            ("Report Name", report_name),
            ("Run Timestamp", datetime.now().isoformat(timespec="seconds")),
            ("Execution Mode", "Thin Report Migration"),
            ("Report Type", "Thin Report"),
            ("Parent Metadata Log", str(parent_ctx.source_path)),
            ("Overall Status", "Failed"),
            ("Run Message", err_msg),
        ]
        write_workbook(log_path, REPORT_LOG_SHEETS, log, summary, "Run Summary")
        return {
            "report_name": report_name, "report_folder": str(report.report_root),
            "report_type": "Thin Report", "pbip_format": "Unknown",
            "files_scanned": 0, "files_changed": 0, "json_changes": 0, "dax_changes": 0,
            "warnings": len(log["Warnings & Manual Review"]), "errors": 1,
            "backup_path": "", "status": "Failed", "log_path": str(log_path),
            "changes_rows": [], "warnings_rows": log["Warnings & Manual Review"], "errors_rows": log["Errors"],
        }

    json_files, ext_files = discover_thin_report_files(report.report_dir)
    all_files = json_files + ext_files
    originals: dict[Path, str] = {}
    proposed: dict[Path, str] = {}
    file_classifications: dict[Path, str] = {}
    json_change_count = 0
    dax_change_count = 0

    for jpath in json_files:
        orig = read_text(jpath)
        originals[jpath] = orig
        proposed[jpath] = orig
        rel_name = str(jpath.relative_to(report.pbip_dir))
        file_classifications[jpath] = "Report Visual/JSON"
        updated, changes, errors = rewrite_pbi_report_json(orig, parent_ctx.rename_plan)
        if errors:
            for err in errors:
                log["Errors"].append({
                    "Input File": rel_name,
                    "Stage": "Report JSON rewrite",
                    "Error Code": "REPORT_JSON_REWRITE_FAILED",
                    "Error Message": err,
                    "Existing Content Preserved": "Yes",
                    "Processing Continued": "No",
                })
            continue
        if updated != orig:
            proposed[jpath] = updated
            grouped: dict[tuple[str, str, str], int] = {}
            for ctype, old_v, new_v in changes:
                grouped[(ctype, old_v, new_v)] = grouped.get((ctype, old_v, new_v), 0) + 1
            for (ctype, old_v, new_v), cnt in sorted(grouped.items()):
                json_change_count += cnt
                log["Semantic & Report Changes"].append({
                    "Input File": rel_name,
                    "Layer": "Report Visual/JSON",
                    "Object": jpath.stem,
                    "Change Type": ctype,
                    "Old Value": old_v,
                    "New Value": new_v,
                    "Occurrences": cnt,
                    "Result": status_label,
                })

    for epath in ext_files:
        orig = read_text(epath)
        originals[epath] = orig
        proposed[epath] = orig
        rel_name = str(epath.relative_to(report.pbip_dir))
        file_classifications[epath] = "Report-Level Measures JSON"
        updated, changes, warnings, errors = rewrite_report_extensions_json(orig, parent_ctx.rename_plan)
        for w in warnings:
            log["Warnings & Manual Review"].append({
                "Input File": rel_name,
                "Warning Code": "DAX_UNQUALIFIED_MEASURE_SHADOW",
                "Category": "Report-Level DAX",
                "Object": epath.name,
                "Warning": w,
                "Impact": "Unqualified reference left unchanged to avoid altering a measure call.",
                "Recommended Review": "Verify whether the reference targets the measure or a renamed column.",
            })
        if errors:
            for err in errors:
                log["Errors"].append({
                    "Input File": rel_name,
                    "Stage": "Report-level DAX rewrite",
                    "Error Code": "REPORT_EXTENSIONS_REWRITE_FAILED",
                    "Error Message": err,
                    "Existing Content Preserved": "Yes",
                    "Processing Continued": "No",
                })
            continue
        if updated != orig:
            proposed[epath] = updated
            grouped_dax: dict[tuple[str, str, str, str], int] = {}
            for m_label, ctype, old_v, new_v in changes:
                grouped_dax[(m_label, ctype, old_v, new_v)] = grouped_dax.get((m_label, ctype, old_v, new_v), 0) + 1
            for (m_label, ctype, old_v, new_v), cnt in sorted(grouped_dax.items()):
                dax_change_count += cnt
                log["Semantic & Report Changes"].append({
                    "Input File": rel_name,
                    "Layer": "Report-Level DAX",
                    "Object": m_label,
                    "Change Type": ctype,
                    "Old Value": old_v,
                    "New Value": new_v,
                    "Occurrences": cnt,
                    "Result": status_label,
                })

    # Fail-closed per report: if any error occurred, preserve all files untouched
    effective_write = write_files and not log["Errors"]
    changed_paths = [p for p in all_files if proposed[p] != originals[p]]

    backup_path_str = ""
    if effective_write and changed_paths and CREATE_BACKUP:
        try:
            backup_path_str = str(create_report_backup(report))
        except Exception as exc:
            log["Errors"].append({
                "Input File": report.pbip_dir.name,
                "Stage": "Pre-write safety backup",
                "Error Code": "BACKUP_CREATION_FAILED",
                "Error Message": str(exc),
                "Existing Content Preserved": "Yes",
                "Processing Continued": "No",
            })
            effective_write = False

    if not effective_write and log["Errors"]:
        proposed = dict(originals)
        changed_paths = []

    files_modified_count = 0
    for path in all_files:
        changed = proposed[path] != originals[path]
        rel_name = str(path.relative_to(report.pbip_dir))
        write_status = "Not Written"
        action = "Unchanged"
        changed_flag = "No"
        msg = "No applicable column renames found."
        if changed:
            if effective_write:
                ok, write_err = verified_atomic_write(path, proposed[path])
                if ok:
                    files_modified_count += 1
                    changed_flag = "Yes"
                    action = "Modified"
                    write_status = "Success"
                    msg = "Thin report migration applied and verified."
                else:
                    log["Errors"].append({
                        "Input File": rel_name,
                        "Stage": "Verified atomic write",
                        "Error Code": "WRITE_VERIFICATION_FAILED",
                        "Error Message": write_err,
                        "Existing Content Preserved": "No",
                        "Processing Continued": "No",
                    })
                    changed_flag = "Error"
                    action = "Failed"
                    write_status = "Failed"
                    msg = write_err
            else:
                changed_flag = "Proposed"
                action = "Would Modify"
                write_status = "Preview Only"
                msg = "Thin report migration previewed (DRY_RUN=True)."
        log["Files Processed"].append({
            "Run Timestamp": datetime.now().isoformat(timespec="seconds"),
            "Input File": rel_name,
            "Input Path": str(path),
            "File Type": "JSON",
            "Classification": file_classifications.get(path, "Report JSON"),
            "Relevant Mapping Found": "Yes" if changed else "No",
            "Changed": changed_flag,
            "Action": action,
            "Write Status": write_status,
            "Message": msg,
            "Input SHA-256": sha(originals[path]),
            "Generated SHA-256": sha(proposed[path]) if changed else "",
        })

    err_count = len(log["Errors"])
    warn_count = len(log["Warnings & Manual Review"])
    if err_count:
        overall = "Completed with errors"
        run_msg = "Validation or write errors occurred. Existing files were preserved."
    elif not write_files:
        overall = "Preview Completed"
        run_msg = (
            f"Dry run completed. {len(changed_paths)} file(s) proposed for modification "
            f"({json_change_count} JSON binding + {dax_change_count} report-level DAX change(s))."
        )
    elif files_modified_count:
        overall = "Completed"
        run_msg = (
            f"Thin report migration completed. {files_modified_count} file(s) modified "
            f"({json_change_count} JSON binding + {dax_change_count} report-level DAX change(s))."
        )
    else:
        overall = "Completed (No Changes Needed)"
        run_msg = "No thin report bindings referenced any renamed semantic columns."

    summary_rows = [
        ("Report Name", report_name),
        ("Run Timestamp", datetime.now().isoformat(timespec="seconds")),
        ("Execution Mode", "Thin Report Migration (Live)" if write_files else "Thin Report Migration (Preview)"),
        ("Report Type", "Thin Report"),
        ("PBIP Format", report.pbip_format),
        ("Report Root Folder", str(report.report_root)),
        ("PBIP Folder", str(report.pbip_dir)),
        ("Report Folder", str(report.report_dir)),
        ("Migration Folder", str(report.migration)),
        ("Parent Metadata Log", str(parent_ctx.source_path)),
        ("Rename Rules Loaded", sum(len(v) for v in parent_ctx.rename_plan.values())),
        ("JSON Files Scanned", len(all_files)),
        ("Files Proposed for Modification", len(changed_paths) if not write_files else 0),
        ("Files Modified", files_modified_count),
        ("Files Unchanged", len(all_files) - (files_modified_count if write_files else len(changed_paths))),
        ("JSON Binding Changes", json_change_count),
        ("Report-Level DAX Changes", dax_change_count),
        ("Backup Created", backup_path_str or ("Not applicable (DRY_RUN)" if not write_files else "None")),
        ("Warnings", warn_count),
        ("Errors", err_count),
        ("PBIP Files Modified", "Yes" if files_modified_count else "No"),
        ("Overall Status", overall),
        ("Run Message", run_msg),
    ]
    write_workbook(log_path, REPORT_LOG_SHEETS, log, summary_rows, "Run Summary")

    return {
        "report_name": report_name,
        "report_folder": str(report.report_root),
        "report_type": "Thin Report",
        "pbip_format": report.pbip_format,
        "files_scanned": len(all_files),
        "files_changed": files_modified_count if write_files else len(changed_paths),
        "json_changes": json_change_count,
        "dax_changes": dax_change_count,
        "warnings": warn_count,
        "errors": err_count,
        "backup_path": backup_path_str,
        "status": overall,
        "log_path": str(log_path),
        "changes_rows": log["Semantic & Report Changes"],
        "warnings_rows": log["Warnings & Manual Review"],
        "errors_rows": log["Errors"],
    }


# =============================================================================
# BATCH RUNNER & ROOT-LEVEL ROLLUP
# =============================================================================
def main() -> int:
    apply_runtime_settings()
    validate_runtime_settings()
    batch_root = Path(ROOT_FOLDER).expanduser().resolve()

    parent_log_path = locate_parent_log(batch_root)
    parent_ctx = load_parent_rename_plan(parent_log_path)
    if parent_ctx.errors:
        for err in parent_ctx.errors:
            print(f"[ERROR] {err}")
        return 1

    reports = discover_thin_reports(batch_root)
    write_files = not DRY_RUN
    mode_text = "Thin Report Migration (Live)" if write_files else "Thin Report Migration (Preview)"

    print(f"\n=== {mode_text} ===")
    print(f"Root Folder:         {batch_root}")
    print(f"Parent Metadata Log: {parent_log_path}")
    print(f"Rename Rules Loaded: {sum(len(v) for v in parent_ctx.rename_plan.values())} column(s) across {len(parent_ctx.rename_plan)} table(s)")
    print(f"Reports Discovered:  {len(reports)}\n")

    if not parent_ctx.rename_plan:
        print("[INFO] No semantic column renames found in the parent Metadata Log. Nothing to update.")

    batch_data = {sheet: [] for sheet in BATCH_SUMMARY_SHEETS}
    results = []
    for report in reports:
        res = process_thin_report(report, parent_ctx, write_files=write_files)
        results.append(res)
        batch_data["Report Breakdown"].append({
            "Report Name": res["report_name"],
            "Report Folder": res["report_folder"],
            "Report Type": res["report_type"],
            "PBIP Format": res["pbip_format"],
            "Files Scanned": res["files_scanned"],
            "Files Changed": res["files_changed"],
            "JSON Binding Changes": res["json_changes"],
            "Report-Level DAX Changes": res["dax_changes"],
            "Warnings": res["warnings"],
            "Errors": res["errors"],
            "Backup Path": res["backup_path"],
            "Status": res["status"],
            "Report Log Path": res["log_path"],
        })
        for crow in res["changes_rows"]:
            batch_data["All Changes"].append({"Report Name": res["report_name"], **crow})
        for wrow in res["warnings_rows"]:
            batch_data["Warnings & Errors"].append({
                "Report Name": res["report_name"],
                "Severity": "Warning",
                "Input File": wrow.get("Input File", ""),
                "Code": wrow.get("Warning Code", ""),
                "Stage / Category": wrow.get("Category", ""),
                "Object": wrow.get("Object", ""),
                "Message": wrow.get("Warning", ""),
            })
        for erow in res["errors_rows"]:
            batch_data["Warnings & Errors"].append({
                "Report Name": res["report_name"],
                "Severity": "Error",
                "Input File": erow.get("Input File", ""),
                "Code": erow.get("Error Code", ""),
                "Stage / Category": erow.get("Stage", ""),
                "Object": "",
                "Message": erow.get("Error Message", ""),
            })
        print(
            f"  - {res['report_name']}: {res['status']} "
            f"(files changed: {res['files_changed']}/{res['files_scanned']}, "
            f"JSON: {res['json_changes']}, DAX: {res['dax_changes']}, "
            f"warnings: {res['warnings']}, errors: {res['errors']})"
        )

    total_errors = sum(r["errors"] for r in results)
    total_warnings = sum(r["warnings"] for r in results)
    total_changed_files = sum(r["files_changed"] for r in results)
    total_json = sum(r["json_changes"] for r in results)
    total_dax = sum(r["dax_changes"] for r in results)
    skipped_thick = sum(1 for r in results if "Thick" in r["report_type"])
    failed_reports = sum(1 for r in results if r["errors"] > 0)

    batch_summary_rows = [
        ("Run Timestamp", datetime.now().isoformat(timespec="seconds")),
        ("Execution Mode", mode_text),
        ("Root Folder", str(batch_root)),
        ("Parent Metadata Log", str(parent_log_path)),
        ("Semantic Tables in Rename Plan", len(parent_ctx.rename_plan)),
        ("Semantic Column Renames Loaded", sum(len(v) for v in parent_ctx.rename_plan.values())),
        ("Reports Discovered", len(results)),
        ("Thin Reports Processed", len(results) - skipped_thick),
        ("Thick Reports Skipped", skipped_thick),
        ("Reports Failed", failed_reports),
        ("Total Files Scanned", sum(r["files_scanned"] for r in results)),
        ("Total Files Changed / Proposed", total_changed_files),
        ("Total JSON Binding Changes", total_json),
        ("Total Report-Level DAX Changes", total_dax),
        ("Total Warnings", total_warnings),
        ("Total Errors", total_errors),
        ("Overall Status", "Completed" if total_errors == 0 else "Completed with errors"),
    ]
    batch_summary_path = batch_root / BATCH_SUMMARY_NAME
    write_workbook(batch_summary_path, BATCH_SUMMARY_SHEETS, batch_data, batch_summary_rows, "Batch Summary")

    print(f"\nBatch summary written to: {batch_summary_path}")
    return 0 if total_errors == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
