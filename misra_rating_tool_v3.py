"""
MISRA Rating Migration Tool v3
Generated for MISRA rating workflow automation.

v2 changes:
- Project metadata input: OEM/Customer, Product, Project Name, RT, Baseline Number.
- Dynamic report title based on project metadata.
- Component auto-assignment based on Path using component_mapping.json.
- Generated code filtering: Gen/... paths are excluded before migration.
- Excel repair fix: no openpyxl Table/ListObject objects are generated.

v3 Changes: 
- GUI updated
"""

from __future__ import annotations

import csv
import json
import os
import re
import traceback
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from collections import Counter, defaultdict
import sys

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    TK_AVAILABLE = True
except Exception:
    tk = None
    filedialog = None
    messagebox = None
    ttk = None
    TK_AVAILABLE = False

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, PieChart, Reference
    from openpyxl.drawing.image import Image
    from openpyxl.chart import BarChart3D
except Exception as exc:  # pragma: no cover
    raise RuntimeError("Missing dependency: openpyxl. Install with: pip install -r requirements.txt") from exc


OFFICIAL_COLUMNS = [
    "Id",
    "State",
    "Error Number",
    "Message",
    "Entity",
    "Path",
    "Line",
    "Provider",
    "Severity",
    "Component",
    "Rate (OK, NOK)",
    "Rating Comment",
    "Rated by",
    "Rated on",
    "Analysis",
]

RATING_COLUMNS = [
    "Component",
    "Rate (OK, NOK)",
    "Rating Comment",
    "Rated by",
    "Rated on",
    "Analysis",
]

RAW_REQUIRED_COLUMNS = [
    "Id",
    "State",
    "Error Number",
    "Message",
    "Entity",
    "Path",
    "Line",
    "Provider",
    "Severity",
]

VALID_RT_VALUES = ["2", "3", "4", "5", "8"]
BASELINE_PATTERN = re.compile(r"^\d{1,2}\.\d{1,2}$")

MATCH_EXACT = "EXACT"
MATCH_LINE_MOVED = "LINE_MOVED"
MATCH_NONE = "NEW"

DEFAULT_COMPONENT_MAPPING = {
    "dcom": "DCOM",
    "dem": "DEM",
    "dsm": "DEM",
    "net": "NET",
    "secoc": "SECURITY",
    "security": "SECURITY",
    "secpr": "SECURITY",
    "hsm": "SECURITY",
    "bldr": "BOOTLOADER",
    "boot": "BOOTLOADER",
    "asw": "ASW",
    "hsw": "HSW",
    "csw": "CSW",
    "cbds": "CBDS",
    "cal": "CSW",
    "nvm": "CSW",
}


@dataclass
class ProjectInfo:
    customer: str
    product: str
    project_name: str
    rt: str
    baseline: str

    def validate(self) -> None:
        if not self.customer.strip():
            raise ValueError("OEM/Customer is required.")
        if not self.product.strip():
            raise ValueError("Product is required.")
        if not self.project_name.strip():
            raise ValueError("Project name is required.")
        if self.rt not in VALID_RT_VALUES:
            raise ValueError("RT must be one of: 2, 3, 4, 5 or 8.")
        if not BASELINE_PATTERN.match(self.baseline):
            raise ValueError('Baseline number must use format "AA.BB", for example "10.01".')

    @property
    def report_title(self) -> str:
        return f"{self.customer.strip()} {self.project_name.strip()} {self.product.strip()} RT{self.rt} BL{self.baseline}"


@dataclass
class MigrationStats:
    total_new_report_before_filter: int = 0
    total_new_report: int = 0
    filtered_generated_raw: int = 0
    filtered_generated_rated: int = 0
    exact_matches: int = 0
    line_moved_matches: int = 0
    new_violations: int = 0
    lost_violations: int = 0
    rated_ok: int = 0
    rated_nok: int = 0
    unrated: int = 0


@dataclass
class MatchResult:
    previous_row: Optional[Dict[str, Any]]
    match_type: str
    line_delta: Optional[int] = None
    previous_id: str = ""
    previous_line: str = ""
    confidence: str = ""


class ComponentMapper:
    def __init__(self, mapping_path: Optional[str] = None):
        self.mapping = DEFAULT_COMPONENT_MAPPING.copy()
        if mapping_path and os.path.isfile(mapping_path):
            with open(mapping_path, "r", encoding="utf-8-sig") as f:
                user_mapping = json.load(f)
            for key, value in user_mapping.items():
                self.mapping[str(key).lower().strip()] = str(value).strip()

    @staticmethod
    def normalize_path(path: Any) -> str:
        if path is None:
            return ""
        text = str(path).strip().replace("\\", "/")
        while "//" in text:
            text = text.replace("//", "/")
        if text.startswith("./"):
            text = text[2:]
        return text

    @classmethod 
    def is_generated_path(cls, path: Any) -> bool: 
        normalized = cls.normalize_path(path).lower().lstrip("/") 
    
        # Verifica si empieza con "gen/" o si contiene "/src_gen/"
        return (normalized.startswith("gen/") or "/gen/" in normalized
                or normalized.startswith("src_gen/") or "/src_gen/" in normalized)

    def detect_component(self, path: Any) -> str:
        normalized = self.normalize_path(path).lower()
        # Prefer path segment matches to avoid accidental substring collisions.
        segments = [seg for seg in normalized.split("/") if seg]
        for key, component in self.mapping.items():
            k = key.lower().strip().strip("/")
            if not k:
                continue
            if k in segments or f"/{k}/" in f"/{normalized}/" or k in normalized:
                return component
        return "UNKNOWN"


class MisraRatingMigrator:
    def __init__(self, line_delta: int = 10, component_mapper: Optional[ComponentMapper] = None):
        self.line_delta = int(line_delta)
        self.component_mapper = component_mapper or ComponentMapper()

    @staticmethod
    def normalize(value: Any) -> str:
        if value is None:
            return ""
        text = str(value).strip().replace("\\", "/")
        while "//" in text:
            text = text.replace("//", "/")
        return text

    @staticmethod
    def normalize_soft(value: Any) -> str:
        return MisraRatingMigrator.normalize(value).lower()

    @staticmethod
    def line_as_int(value: Any) -> Optional[int]:
        try:
            if value is None or str(value).strip() == "":
                return None
            return int(float(str(value).strip()))
        except Exception:
            return None

    @staticmethod
    def rating_text(value: Any) -> str:
        return MisraRatingMigrator.normalize_soft(value)

    def exact_key(self, row: Dict[str, Any]) -> Tuple[str, str, str, str]:
        line_value = self.line_as_int(row.get("Line"))
        return (
            self.normalize_soft(row.get("Error Number")),
            self.normalize_soft(row.get("Path")),
            str(line_value) if line_value is not None else self.normalize_soft(row.get("Line")),
            self.normalize_soft(row.get("Entity")),
        )

    def movable_key(self, row: Dict[str, Any]) -> Tuple[str, str, str, str]:
        return (
            self.normalize_soft(row.get("Error Number")),
            self.normalize_soft(row.get("Path")),
            self.normalize_soft(row.get("Entity")),
            self.normalize_soft(row.get("Message")),
        )

    def filter_generated(self, rows: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], int]:
        filtered = []
        removed = 0
        for row in rows:
            if self.component_mapper.is_generated_path(row.get("Path")):
                removed += 1
            else:
                filtered.append(row)
        return filtered, removed

    def build_indexes(self, rated_rows: List[Dict[str, Any]]):
        exact_index: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
        movable_index: Dict[Tuple[str, str, str, str], List[Dict[str, Any]]] = {}
        for row in rated_rows:
            exact_index[self.exact_key(row)] = row
            movable_index.setdefault(self.movable_key(row), []).append(row)
        return exact_index, movable_index

    def find_match(
        self,
        raw_row: Dict[str, Any],
        exact_index: Dict[Tuple[str, str, str, str], Dict[str, Any]],
        movable_index: Dict[Tuple[str, str, str, str], List[Dict[str, Any]]],
    ) -> MatchResult:
        exact = exact_index.get(self.exact_key(raw_row))
        if exact is not None:
            return MatchResult(exact, MATCH_EXACT, 0, self.normalize(exact.get("Id")), self.normalize(exact.get("Line")), "High")

        raw_line = self.line_as_int(raw_row.get("Line"))
        candidates = movable_index.get(self.movable_key(raw_row), [])
        best = None
        best_delta = None
        if raw_line is not None:
            for candidate in candidates:
                candidate_line = self.line_as_int(candidate.get("Line"))
                if candidate_line is None:
                    continue
                delta = abs(raw_line - candidate_line)
                if delta <= self.line_delta and (best_delta is None or delta < best_delta):
                    best = candidate
                    best_delta = delta

        if best is not None:
            return MatchResult(best, MATCH_LINE_MOVED, best_delta, self.normalize(best.get("Id")), self.normalize(best.get("Line")), "Medium-High")

        return MatchResult(None, MATCH_NONE, None, "", "", "New violation")

    def choose_component(self, raw_row: Dict[str, Any], previous_row: Optional[Dict[str, Any]]) -> str:
        historical_component = ""
        if previous_row is not None:
            historical_component = self.normalize(previous_row.get("Component"))
        if historical_component:
            return historical_component
        detected = self.component_mapper.detect_component(raw_row.get("Path"))
        return detected or "UNKNOWN"

    def migrate(self, raw_rows: List[Dict[str, Any]], rated_rows: List[Dict[str, Any]]):
        stats = MigrationStats(total_new_report_before_filter=len(raw_rows))
        raw_rows, stats.filtered_generated_raw = self.filter_generated(raw_rows)
        rated_rows, stats.filtered_generated_rated = self.filter_generated(rated_rows)
        stats.total_new_report = len(raw_rows)

        exact_index, movable_index = self.build_indexes(rated_rows)
        output_rows: List[Dict[str, Any]] = []
        new_rows: List[Dict[str, Any]] = []
        log_rows: List[Dict[str, Any]] = []
        matched_previous_keys = set()

        for raw in raw_rows:
            match = self.find_match(raw, exact_index, movable_index)
            previous = match.previous_row
            out = {col: raw.get(col, "") for col in OFFICIAL_COLUMNS}

            out["Component"] = self.choose_component(raw, previous)

            if previous is not None:
                matched_previous_keys.add(self.exact_key(previous))
                for col in RATING_COLUMNS:
                    if col == "Component":
                        continue
                    out[col] = previous.get(col, "")
                if match.match_type == MATCH_EXACT:
                    stats.exact_matches += 1
                elif match.match_type == MATCH_LINE_MOVED:
                    stats.line_moved_matches += 1
            else:
                stats.new_violations += 1
                out["Rate (OK, NOK)"] = ""
                out["Rating Comment"] = ""
                out["Rated by"] = ""
                out["Rated on"] = ""
                out["Analysis"] = "New"
                new_rows.append(out.copy())

            output_rows.append(out)
            log_rows.append({
                "Current Id": raw.get("Id", ""),
                "Current Error Number": raw.get("Error Number", ""),
                "Current Path": raw.get("Path", ""),
                "Current Entity": raw.get("Entity", ""),
                "Current Line": raw.get("Line", ""),
                "Detected Component": self.component_mapper.detect_component(raw.get("Path")),
                "Final Component": out.get("Component", ""),
                "Migration Status": match.match_type,
                "Confidence": match.confidence,
                "Previous Id": match.previous_id,
                "Previous Line": match.previous_line,
                "Line Delta": "" if match.line_delta is None else match.line_delta,
            })

        lost_rows: List[Dict[str, Any]] = []
        previous_ids_used = {log.get("Previous Id") for log in log_rows if log.get("Previous Id")}
        for rated in rated_rows:
            if self.exact_key(rated) in matched_previous_keys:
                continue
            if self.normalize(rated.get("Id")) in previous_ids_used:
                continue
            lost = {col: rated.get(col, "") for col in OFFICIAL_COLUMNS}
            lost_rows.append(lost)

        stats.lost_violations = len(lost_rows)
        for row in output_rows:
            rate = self.rating_text(row.get("Rate (OK, NOK)"))
            if rate == "ok":
                stats.rated_ok += 1
            elif rate == "nok":
                stats.rated_nok += 1
            else:
                stats.unrated += 1

        return output_rows, new_rows, lost_rows, log_rows, stats


class MisraFileReader:
    @staticmethod
    def read(path: str) -> List[Dict[str, Any]]:
        suffix = Path(path).suffix.lower()
        if suffix == ".csv":
            return MisraFileReader.read_csv(path)
        if suffix in (".xlsx", ".xlsm"):
            return MisraFileReader.read_xlsx(path)
        raise ValueError(f"Unsupported file type: {suffix}. Use CSV, XLSX or XLSM.")

    @staticmethod
    def read_csv(path: str) -> List[Dict[str, Any]]:
        encodings = ["utf-8-sig", "utf-8", "latin-1"]
        last_error = None
        for enc in encodings:
            try:
                with open(path, "r", newline="", encoding=enc) as f:
                    lines = f.read().splitlines()
                header_idx = MisraFileReader.find_header_in_lines(lines)
                if header_idx is None:
                    raise ValueError("Header row not found. Expected Id, Error Number and Path columns.")
                reader = csv.DictReader(lines[header_idx:])
                rows = []
                for row in reader:
                    if not row:
                        continue
                    clean = {str(k).strip(): ("" if v is None else str(v).strip()) for k, v in row.items() if k is not None}
                    if any(clean.get(col, "") for col in RAW_REQUIRED_COLUMNS):
                        rows.append(clean)
                return MisraFileReader.ensure_official_columns(rows)
            except Exception as exc:
                last_error = exc
        raise RuntimeError(f"Could not read CSV: {last_error}")

    @staticmethod
    def find_header_in_lines(lines: List[str]) -> Optional[int]:
        for idx, line in enumerate(lines):
            if "Id" in line and "Error Number" in line and "Path" in line:
                return idx
        return None

    @staticmethod
    def read_xlsx(path: str) -> List[Dict[str, Any]]:
        wb = load_workbook(path, data_only=True)
        ws = wb["Report"] if "Report" in wb.sheetnames else wb[wb.sheetnames[0]]
        header_row = None
        headers: List[str] = []
        for r in range(1, min(ws.max_row, 40) + 1):
            values = [MisraRatingMigrator.normalize(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
            if "Id" in values and "Error Number" in values and "Path" in values:
                header_row = r
                headers = values
                break
        if header_row is None:
            raise ValueError("Header row not found in XLSX. Expected Id, Error Number and Path columns.")

        rows: List[Dict[str, Any]] = []
        for r in range(header_row + 1, ws.max_row + 1):
            data = {}
            has_data = False
            for c, header in enumerate(headers, start=1):
                if not header:
                    continue
                value = ws.cell(r, c).value
                if value is not None and str(value).strip() != "":
                    has_data = True
                data[header] = "" if value is None else value
            if has_data and any(data.get(col, "") for col in RAW_REQUIRED_COLUMNS):
                rows.append(data)
        return MisraFileReader.ensure_official_columns(rows)

    @staticmethod
    def ensure_official_columns(rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        fixed = []
        for row in rows:
            new = {col: row.get(col, "") for col in OFFICIAL_COLUMNS}
            for k, v in row.items():
                if k not in new:
                    new[k] = v
            fixed.append(new)
        return fixed


class RatingQualityAnalyzer:
    """Heuristic screening only. Flags items for engineering review; never changes ratings."""
    GENERIC = {"no functional impact", "no impact", "not affected", "no risk",
               "same as pf", "platform file", "fixed", "ok", "no issue",
               "doesn't have a functional impact", "does not have a functional impact"}

    @classmethod
    def analyze(cls, rows):
        reviews = []
        counts = Counter()
        by_component = defaultdict(Counter)
        by_person = defaultdict(Counter)
        for row in rows:
            rate = str(row.get("Rate (OK, NOK)") or "").strip().upper()
            comment = str(row.get("Rating Comment") or "").strip()
            person = str(row.get("Rated by") or "").strip()
            date = str(row.get("Rated on") or "").strip()
            comp = str(row.get("Component") or "UNKNOWN").strip() or "UNKNOWN"
            reasons = []
            if rate not in ("OK", "NOK"):
                reasons.append("Missing or invalid rating")
            if rate in ("OK", "NOK") and not comment:
                reasons.append("Rated without justification")
            if comment:
                normalized = re.sub(r"[^a-z0-9 ]", " ", comment.lower())
                normalized = " ".join(normalized.split())
                if normalized in cls.GENERIC or (len(normalized) < 28 and any(g in normalized for g in cls.GENERIC)):
                    reasons.append("Generic / insufficient justification")
                elif len(normalized) < 20:
                    reasons.append("Very short justification")
            if rate in ("OK", "NOK") and not person:
                reasons.append("Missing evaluator")
            if rate in ("OK", "NOK") and not date:
                reasons.append("Missing evaluation date")
            if rate == "NOK" and comment and not any(k in comment.lower() for k in ("fix", "task", "change", "update", "correct", "remove", "modify", "implement", "ticket", "issue", "resolve")):
                reasons.append("NOK: action not evident in comment")
            if rate == "OK" and str(row.get("Severity") or "").lower() == "required" and (not comment or "Generic / insufficient justification" in reasons):
                reasons.append("Required rule: justification needs attention")
            priority = "HIGH" if ("Rated without justification" in reasons or "Required rule: justification needs attention" in reasons or "Missing or invalid rating" in reasons) else ("MEDIUM" if reasons else "NONE")
            counts["Total"] += 1
            counts["OK" if rate == "OK" else "NOK" if rate == "NOK" else "Unrated"] += 1
            counts["Flagged" if reasons else "No flags"] += 1
            if priority == "HIGH": counts["High priority"] += 1
            by_component[comp]["Total"] += 1
            if reasons: by_component[comp]["Flagged"] += 1
            if person:
                by_person[person]["Total"] += 1
                if reasons: by_person[person]["Flagged"] += 1
            reviews.append({
                "Id": row.get("Id", ""), "Component": comp, "Severity": row.get("Severity", ""),
                "Error Number": row.get("Error Number", ""), "Rate (OK, NOK)": row.get("Rate (OK, NOK)", ""),
                "Rating Comment": comment, "Rated by": person, "Rated on": date,
                "Review Priority": priority, "Review Findings": "; ".join(reasons),
                "Path": row.get("Path", ""), "Line": row.get("Line", ""),
            })
        return reviews, counts, by_component, by_person


class MisraReportWriter:
    TITLE_LINE_2 = "Misra Report"

    def __init__(self, project_info: ProjectInfo):
        self.project_info = project_info
         # Blanco para el titulo
        self.red_fill = PatternFill("solid", fgColor="FFFFFF")
        self.dark_fill = PatternFill("solid", fgColor="FFFFFF")
        # Azul claro para los headers
        self.header_fill = PatternFill("solid", fgColor="9BC2E6")
        self.ok_fill = PatternFill("solid", fgColor="C6EFCE")
        self.nok_fill = PatternFill("solid", fgColor="FFC7CE")
        self.new_fill = PatternFill("solid", fgColor="FFF2CC")
        self.moved_fill = PatternFill("solid", fgColor="DDEBF7")
        self.lost_fill = PatternFill("solid", fgColor="E4DFEC")
        self.thin = Side(style="thin", color="D0D0D0")
        self.border = Border(left=self.thin, right=self.thin, top=self.thin, bottom=self.thin)

    @property
    def title_line_1(self) -> str:
        return self.project_info.report_title

    def write(self, output_path: str, report_rows, new_rows, lost_rows, log_rows, stats: MigrationStats) -> None:
        wb = Workbook()
        ws_report = wb.active
        ws_report.title = "Report"
        self.write_report_sheet(ws_report, report_rows)

        self.write_pivot_sheet(wb.create_sheet("Pivot"), report_rows)
        self.write_dashboard(wb.create_sheet("Dashboard"), stats, report_rows)
        self.write_project_info(wb.create_sheet("Project Information"), stats)
        self.write_table_sheet(wb.create_sheet("New Violations"), "New Violations", new_rows, OFFICIAL_COLUMNS, self.new_fill)
        self.write_table_sheet(wb.create_sheet("Lost Violations"), "Lost / Resolved Violations", lost_rows, OFFICIAL_COLUMNS, self.lost_fill)

        log_columns = [
            "Current Id", "Current Error Number", "Current Path", "Current Entity", "Current Line",
            "Detected Component", "Final Component", "Migration Status", "Confidence", "Previous Id", "Previous Line", "Line Delta",
        ]
        self.write_table_sheet(wb.create_sheet("Migration Log"), "Migration Log", log_rows, log_columns, self.moved_fill)
        reviews, counts, by_comp, by_person = RatingQualityAnalyzer.analyze(report_rows)
        self.write_rating_review(wb.create_sheet("Rating Review"), reviews)
        self.write_rating_summary(wb.create_sheet("Rating Analysis"), counts, by_comp, by_person)
        wb.save(output_path)

    def write_rating_review(self, ws, reviews):
        columns = ["Id", "Component", "Severity", "Error Number", "Rate (OK, NOK)",
                   "Rating Comment", "Rated by", "Rated on", "Review Priority",
                   "Review Findings", "Path", "Line"]
        self.write_table_sheet(ws, "Rating Quality Review - heuristic flags", reviews, columns, self.new_fill)
        for row in range(4, ws.max_row + 1):
            priority = ws.cell(row, 9).value
            if priority == "HIGH": ws.cell(row, 9).fill = self.nok_fill
            elif priority == "MEDIUM": ws.cell(row, 9).fill = self.new_fill
        ws.column_dimensions["J"].width = 65

    def write_rating_summary(self, ws, counts, by_comp, by_person):
        self.write_banner(ws, 5)
        ws.cell(4, 1, "RATING QUALITY ANALYSIS")
        ws.cell(4, 1).font = Font(bold=True, size=14, color="B5121B")
        ws.cell(5, 1, "Heuristic review only: flags do not alter developer ratings or certify compliance.")
        ws.merge_cells("A5:E5")
        for r, key in enumerate(["Total", "OK", "NOK", "Unrated", "Flagged", "No flags", "High priority"], 7):
            ws.cell(r, 1, key)
            ws.cell(r, 2, counts[key])
            ws.cell(r, 1).fill = self.header_fill
        ws.cell(16, 1, "Component")
        ws.cell(16, 2, "Total")
        ws.cell(16, 3, "Flagged")
        r = 17
        for comp, values in sorted(by_comp.items()):
            ws.cell(r, 1, comp); ws.cell(r, 2, values["Total"]); ws.cell(r, 3, values["Flagged"])
            r += 1
        ws.cell(16, 5, "Evaluator")
        ws.cell(16, 6, "Total")
        ws.cell(16, 7, "Flagged")
        rr = 17
        for person, values in sorted(by_person.items()):
            ws.cell(rr, 5, person); ws.cell(rr, 6, values["Total"]); ws.cell(rr, 7, values["Flagged"])
            rr += 1
        for col in (1, 2, 3, 5, 6, 7):
            ws.cell(16, col).fill = self.header_fill
            ws.cell(16, col).font = Font(bold=True)
        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 16
        ws.column_dimensions["D"].width = 4
        ws.column_dimensions["E"].width = 26
        ws.column_dimensions["F"].width = 14
        ws.column_dimensions["G"].width = 14
        ws.freeze_panes = "A16"

    def write_banner(self, ws, max_col: int) -> None:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        ws.cell(1, 1, self.title_line_1)
        ws.cell(2, 1, self.TITLE_LINE_2)
        for r in (1, 2):
            cell = ws.cell(r, 1)
            cell.font = Font(bold=False, color="5B9BD5", size=18 if r == 1 else 18)
            cell.fill = self.dark_fill if r == 1 else self.red_fill
            cell.alignment = Alignment(horizontal="center")

    def write_report_sheet(self, ws, rows: List[Dict[str, Any]]) -> None:
        max_col = len(OFFICIAL_COLUMNS)
        self.write_banner(ws, max_col)
        for c, header in enumerate(OFFICIAL_COLUMNS, start=1):
            cell = ws.cell(3, c, header)
            cell.font = Font(bold=True)
            cell.fill = self.header_fill
            cell.border = self.border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r, row in enumerate(rows, start=4):
            for c, header in enumerate(OFFICIAL_COLUMNS, start=1):
                cell = ws.cell(r, c, row.get(header, ""))
                cell.border = self.border
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                if header == "Rate (OK, NOK)":
                    rate = MisraRatingMigrator.normalize_soft(cell.value)
                    if rate == "ok":
                        cell.fill = self.ok_fill
                    elif rate == "nok":
                        cell.fill = self.nok_fill
                if header == "Analysis" and MisraRatingMigrator.normalize_soft(cell.value) == "new":
                    cell.fill = self.new_fill
        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:{get_column_letter(max_col)}{max(ws.max_row, 3)}"
        self.set_widths(ws, OFFICIAL_COLUMNS)

    def write_pivot_sheet(self, ws, rows: List[Dict[str, Any]]) -> None:
        self.write_banner(ws, 3)
        headers = ["Component", "Unrated Misras"]
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(4, c, h)
            cell.font = Font(bold=True)
            cell.fill = self.header_fill
            cell.border = self.border
        counts: Dict[str, int] = {}
        for row in rows:
            rate = MisraRatingMigrator.normalize_soft(row.get("Rate (OK, NOK)"))
            if rate not in ("ok", "nok"):
                comp = MisraRatingMigrator.normalize(row.get("Component")) or "UNKNOWN"
                counts[comp] = counts.get(comp, 0) + 1
        r = 5
        for comp in sorted(counts):
            ws.cell(r, 1, comp)
            ws.cell(r, 2, counts[comp])
            ws.cell(r, 1).border = self.border
            ws.cell(r, 2).border = self.border
            r += 1
        ws.cell(r, 1, "Grand Total")
        ws.cell(r, 2, sum(counts.values()))
        ws.cell(r, 1).font = ws.cell(r, 2).font = Font(bold=True)
        ws.cell(r, 1).border = ws.cell(r, 2).border = self.border
        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 18

    def write_dashboard(self, ws, stats: MigrationStats, report_rows: List[Dict[str, Any]]) -> None:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
        ws.cell(1, 1, f"MISRA Rating Migration Dashboard - {self.title_line_1}")
        ws.cell(1, 1).font = Font(bold=True, color="5B9BD5", size=16)
        ws.cell(1, 1).fill = self.red_fill
        ws.cell(1, 1).alignment = Alignment(horizontal="center")
        
        #try:
            # Importar logo de bosch
        #    img = Image("C:\Users\RLH1GA\Pictures\Bosch_Logo.png") 
            
            # Opcional: Ajusta el tamaño de la imagen en píxeles si es muy grande
        #    img.width = 120   
        #    img.height = 40   
            
            # Ancla la imagen a la celda G1 (al lado de la celda fusionada F1)
        #    ws.add_image(img, 'G1') 
        #except Exception as e:
        #    print(f"No se pudo cargar la imagen: {e}")
        
        metrics = [
            ("Raw Axivion Rows Before Gen Filter", stats.total_new_report_before_filter),
            ("Filtered Generated Files from Raw Report", stats.filtered_generated_raw),
            ("Filtered Generated Files from Rated Report", stats.filtered_generated_rated),
            ("Total Violations After Gen Filter", stats.total_new_report),
            ("Exact Matches", stats.exact_matches),
            ("Line-Moved Matches", stats.line_moved_matches),
            ("New Violations", stats.new_violations),
            ("Lost / Resolved Violations", stats.lost_violations),
            ("Rated OK", stats.rated_ok),
            ("Rated NOK", stats.rated_nok),
            ("Unrated", stats.unrated),
        ]
        ws.cell(3, 1, "Metric")
        ws.cell(3, 2, "Count")
        for c in (1, 2):
            ws.cell(3, c).font = Font(bold=True)
            ws.cell(3, c).fill = self.header_fill
            ws.cell(3, c).border = self.border
        for idx, (metric, value) in enumerate(metrics, start=4):
            ws.cell(idx, 1, metric)
            ws.cell(idx, 2, value)
            ws.cell(idx, 1).border = self.border
            ws.cell(idx, 2).border = self.border

        start = 18
        for c, h in enumerate(["Component", "Total", "Unrated"], start=1):
            ws.cell(start, c, h)
            ws.cell(start, c).font = Font(bold=True)
            ws.cell(start, c).fill = self.header_fill
            ws.cell(start, c).border = self.border
        comp_total: Dict[str, int] = {}
        comp_unrated: Dict[str, int] = {}
        for row in report_rows:
            comp = MisraRatingMigrator.normalize(row.get("Component")) or "UNKNOWN"
            comp_total[comp] = comp_total.get(comp, 0) + 1
            if MisraRatingMigrator.normalize_soft(row.get("Rate (OK, NOK)")) not in ("ok", "nok"):
                comp_unrated[comp] = comp_unrated.get(comp, 0) + 1
        r = start + 1
        for comp in sorted(comp_total):
            ws.cell(r, 1, comp)
            ws.cell(r, 2, comp_total.get(comp, 0))
            ws.cell(r, 3, comp_unrated.get(comp, 0))
            for c in (1, 2, 3):
                ws.cell(r, c).border = self.border
            r += 1
        if r > start + 1:
            bar = BarChart()
            bar.title = "Violations by Component"
            bar.y_axis.title = "Count"
            bar.x_axis.title = "Component"
            data = Reference(ws, min_col=2, min_row=start, max_row=r - 1)
            cats = Reference(ws, min_col=1, min_row=start + 1, max_row=r - 1)
            bar.add_data(data, titles_from_data=True)
            bar.set_categories(cats)
            bar.height = 8
            bar.width = 14
            ws.add_chart(bar, "E3")

        if stats.total_new_report > 0:
            pie = PieChart()
            pie.title = "Migration Status"
            labels = Reference(ws, min_col=1, min_row=8, max_row=10)
            data = Reference(ws, min_col=2, min_row=8, max_row=10)
            pie.add_data(data, titles_from_data=False)
            pie.set_categories(labels)
            pie.height = 8
            pie.width = 9
            ws.add_chart(pie, "E20")
        ws.column_dimensions["A"].width = 42
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 16

    def write_project_info(self, ws, stats: MigrationStats) -> None:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
        ws.cell(1, 1, "Project Information")
        ws.cell(1, 1).font = Font(bold=True, color="5B9BD5", size=16)
        ws.cell(1, 1).fill = self.red_fill
        
        #try:
            # Importar logo de bosch
        #    img = Image('C:\Users\RLH1GA\Pictures\Bosch_Logo.png') 
            
            # Opcional: Ajusta el tamaño de la imagen en píxeles si es muy grande
        #    img.width = 120   
        #    img.height = 40   
            
            # Ancla la imagen a la celda G1 (al lado de la celda fusionada F1)
        #    ws.add_image(img, 'G1') 
        #except Exception as e:
        #    print(f"No se pudo cargar la imagen: {e}")        
        
        info = [
            ("OEM/Customer", self.project_info.customer),
            ("Product", self.project_info.product),
            ("Project Name", self.project_info.project_name),
            ("RT", self.project_info.rt),
            ("Baseline Number", self.project_info.baseline),
            ("Report Title", self.project_info.report_title),
            ("Generated On", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("Raw Axivion Rows Before Gen Filter", stats.total_new_report_before_filter),
            ("Filtered Generated Files from Raw Report", stats.filtered_generated_raw),
            ("Filtered Generated Files from Rated Report", stats.filtered_generated_rated),
        ]
        for r, (field, value) in enumerate(info, start=3):
            ws.cell(r, 1, field)
            ws.cell(r, 2, value)
            ws.cell(r, 1).font = Font(bold=True)
            ws.cell(r, 1).fill = self.header_fill
            ws.cell(r, 1).border = self.border
            ws.cell(r, 2).border = self.border
        ws.column_dimensions["A"].width = 38
        ws.column_dimensions["B"].width = 60

    def write_table_sheet(self, ws, title: str, rows: List[Dict[str, Any]], columns: List[str], fill: PatternFill) -> None:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(columns), 1))
        ws.cell(1, 1, title)
        ws.cell(1, 1).font = Font(bold=True, color="FFFFFF", size=14)
        ws.cell(1, 1).fill = fill
        ws.cell(1, 1).alignment = Alignment(horizontal="center")
        for c, header in enumerate(columns, start=1):
            cell = ws.cell(3, c, header)
            cell.font = Font(bold=True)
            cell.fill = self.header_fill
            cell.border = self.border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r, row in enumerate(rows, start=4):
            for c, header in enumerate(columns, start=1):
                cell = ws.cell(r, c, row.get(header, ""))
                cell.border = self.border
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:{get_column_letter(len(columns))}{max(ws.max_row, 3)}"
        self.set_widths(ws, columns)

    @staticmethod
    def set_widths(ws, columns: List[str]) -> None:
        preferred = {
            "Id": 42,
            "State": 12,
            "Error Number": 18,
            "Message": 42,
            "Entity": 34,
            "Path": 60,
            "Line": 10,
            "Provider": 12,
            "Severity": 12,
            "Component": 16,
            "Rate (OK, NOK)": 16,
            "Rating Comment": 62,
            "Rated by": 18,
            "Rated on": 16,
            "Analysis": 18,
            "Current Path": 60,
            "Detected Component": 20,
            "Final Component": 20,
        }
        for c, header in enumerate(columns, start=1):
            ws.column_dimensions[get_column_letter(c)].width = preferred.get(header, 24)


class MisraGui(tk.Tk if TK_AVAILABLE else object):
    def __init__(self):
        if not TK_AVAILABLE:
            raise RuntimeError("Tkinter is not available. On Windows, install Python with Tcl/Tk enabled.")
        super().__init__()
        self.title("MISRA Rating Migration & Quality Review | Bosch")
        self.geometry("1120x850")
        self.minsize(980, 760)
        self.create_widgets()

    def create_widgets(self):
        self.configure(bg="#F3F5F7")
        style = ttk.Style(self)
        if "clam" in style.theme_names(): style.theme_use("clam")
        style.configure("TFrame", background="#F3F5F7")
        style.configure("TLabel", background="#F3F5F7", foreground="#273746", font=("Segoe UI", 10))
        style.configure("TLabelframe", background="#FFFFFF", bordercolor="#D5DCE2", relief="solid")
        style.configure("TLabelframe.Label", background="#FFFFFF", foreground="#B5121B", font=("Segoe UI", 11, "bold"))
        style.configure("TEntry", padding=6)
        style.configure("Accent.TButton", background="#B5121B", foreground="white", padding=(20, 11), font=("Segoe UI", 10, "bold"))
        style.map("Accent.TButton", background=[("active", "#8E1017")])
        style.configure("TButton", padding=(10, 7), font=("Segoe UI", 9))
        style.configure("TProgressbar", background="#B5121B")
        self._images = []
        hero = tk.Frame(self, bg="white")
        hero.pack(fill="x")
        self._load_brand_image(hero, "BannerBosch.jpg", (1080, 70), fill=True)
        brand = tk.Frame(hero, bg="white", padx=22, pady=12)
        brand.pack(fill="x")
        self._load_brand_image(brand, "Logo_Bosch_B&W.png", (170, 44))
        tk.Label(brand, text="MISRA  |  RATING MIGRATION & QUALITY REVIEW", bg="white", fg="#202D3A", font=("Segoe UI", 16, "bold")).pack(side="left", padx=20)
        tk.Label(brand, text="v3.0", bg="#B5121B", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side="right")
        body = tk.Frame(self, bg="#F3F5F7", padx=20, pady=12)
        body.pack(fill="both", expand=True)
        tk.Label(body, text="Generate the official report and review rating quality without changing developer decisions.", bg="#F3F5F7", fg="#5A6978", font=("Segoe UI", 10)).pack(anchor="w", pady=(0, 10))
        project = ttk.LabelFrame(body, text="  01  PROJECT INFORMATION  ", padding=12)
        project.pack(fill="x", pady=(0, 10))
        self.customer_var = tk.StringVar(value="Lucid")
        self.product_var = tk.StringVar(value="ESP10")
        self.project_var = tk.StringVar(value="Midsize")
        self.rt_var = tk.StringVar(value="4")
        self.baseline_var = tk.StringVar(value="10.01")
        labels = ["OEM/Customer", "Product", "Project Name", "RT", "Baseline Number"]
        vars_ = [self.customer_var, self.product_var, self.project_var, self.rt_var, self.baseline_var]
        for i, (label, var) in enumerate(zip(labels, vars_)):
            ttk.Label(project, text=label, background="white").grid(row=i // 3, column=(i % 3) * 2, sticky="w", padx=(8, 5), pady=7)
            if label == "RT":
                ttk.Combobox(project, textvariable=var, values=VALID_RT_VALUES, width=9, state="readonly").grid(row=i // 3, column=(i % 3) * 2 + 1, sticky="ew", padx=(0, 12), pady=7)
            else:
                ttk.Entry(project, textvariable=var, width=20).grid(row=i // 3, column=(i % 3) * 2 + 1, sticky="ew", padx=(0, 12), pady=7)
        for col in (1, 3, 5): project.columnconfigure(col, weight=1)
        frm = ttk.LabelFrame(body, text="  02  INPUTS & OUTPUT  ", padding=12)
        frm.pack(fill="x", pady=(0, 10))
        self.raw_var = tk.StringVar()
        self.rated_var = tk.StringVar()
        self.mapping_var = tk.StringVar(value=str(self.resource_path("component_mapping.json")) if self.resource_path("component_mapping.json").exists() else "")
        self.out_var = tk.StringVar(value=str(Path.home() / "Desktop"))
        self.delta_var = tk.StringVar(value="10")
        self.basename_var = tk.StringVar(value="Misra_Rating_Merged")
        self.file_row(frm, 0, "New Axivion CSV", self.raw_var, self.pick_raw)
        self.file_row(frm, 1, "Previous rated report", self.rated_var, self.pick_rated)
        self.file_row(frm, 2, "Component mapping (optional)", self.mapping_var, self.pick_mapping)
        self.file_row(frm, 3, "Output folder", self.out_var, self.pick_output_folder)
        ttk.Label(frm, text="Line movement tolerance", background="white").grid(row=4, column=0, sticky="w", padx=10, pady=5)
        ttk.Entry(frm, textvariable=self.delta_var, width=10).grid(row=4, column=1, sticky="w", padx=10, pady=5)
        ttk.Label(frm, text="Output base name", background="white").grid(row=5, column=0, sticky="w", padx=10, pady=5)
        ttk.Entry(frm, textvariable=self.basename_var).grid(row=5, column=1, sticky="ew", padx=10, pady=5)
        frm.columnconfigure(1, weight=1)
        buttons = ttk.Frame(body)
        buttons.pack(fill="x", pady=(0, 8))
        ttk.Button(buttons, text="GENERATE REPORT + RATING ANALYSIS", style="Accent.TButton", command=self.run_migration).pack(side="left")
        ttk.Button(buttons, text="Clear log", command=lambda: self.log.delete("1.0", "end")).pack(side="left", padx=12)
        self.progress = ttk.Progressbar(body, mode="indeterminate")
        self.progress.pack(fill="x", pady=(0, 8))
        self.log = tk.Text(body, height=8, wrap="word", font=("Consolas", 9), bg="#172B3A", fg="#EAF1F6", insertbackground="white", relief="flat", padx=12, pady=10)
        self.log.pack(fill="both", expand=True)
        self.write_log("Ready. Select the Axivion export and the previous official report.")

    @staticmethod
    def resource_path(name):
        base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
        return base / name

    def _load_brand_image(self, parent, name, size, fill=False):
        path = self.resource_path(name)
        if not path.exists(): return
        try:
            from PIL import Image as PILImage, ImageTk
            im = PILImage.open(path).convert("RGB")
            im.thumbnail(size, PILImage.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(im, master=self)
            self._images.append(photo)
            label = tk.Label(parent, image=photo, bg="white", bd=0)
            if fill: label.pack(fill="x")
            else: label.pack(side="left")
        except Exception as exc:
            print("Brand image unavailable:", exc)

    def file_row(self, parent, row, label, var, command):
        padding = {"padx": 10, "pady": 5}
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", **padding)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, sticky="ew", **padding)
        ttk.Button(parent, text="Browse", command=command).grid(row=row, column=2, sticky="e", **padding)

    def pick_raw(self):
        path = filedialog.askopenfilename(title="Select raw Axivion CSV", filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if path:
            self.raw_var.set(path)

    def pick_rated(self):
        path = filedialog.askopenfilename(title="Select previous rated MISRA report", filetypes=[("MISRA reports", "*.csv *.xlsx *.xlsm"), ("All files", "*.*")])
        if path:
            self.rated_var.set(path)

    def pick_mapping(self):
        path = filedialog.askopenfilename(title="Select component_mapping.json", filetypes=[("JSON files", "*.json"), ("All files", "*.*")])
        if path:
            self.mapping_var.set(path)

    def pick_output_folder(self):
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self.out_var.set(path)

    def write_log(self, text: str):
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log.insert("end", f"[{stamp}] {text}\n")
        self.log.see("end")
        self.update_idletasks()

    def validate(self):
        project_info = ProjectInfo(
            self.customer_var.get().strip(),
            self.product_var.get().strip(),
            self.project_var.get().strip(),
            self.rt_var.get().strip(),
            self.baseline_var.get().strip(),
        )
        project_info.validate()
        raw = self.raw_var.get().strip()
        rated = self.rated_var.get().strip()
        mapping = self.mapping_var.get().strip()
        out = self.out_var.get().strip()
        base = self.basename_var.get().strip() or "Misra_Rating_Merged"
        if not raw or not os.path.isfile(raw):
            raise ValueError("Select a valid new raw Axivion CSV file.")
        if not rated or not os.path.isfile(rated):
            raise ValueError("Select a valid previous rated CSV/XLSX file.")
        if mapping and not os.path.isfile(mapping):
            raise ValueError("Select a valid component_mapping.json file or leave the default path unchanged if the file exists.")
        if not out or not os.path.isdir(out):
            raise ValueError("Select a valid output folder.")
        try:
            delta = int(self.delta_var.get().strip())
        except Exception:
            raise ValueError("Line movement tolerance must be an integer.")
        if delta < 0:
            raise ValueError("Line movement tolerance must be >= 0.")
        return project_info, raw, rated, mapping, out, delta, base

    def run_migration(self):
        try:
            project_info, raw_path, rated_path, mapping_path, out_folder, delta, base = self.validate()
            self.progress.start(10)
            self.write_log(f"Report title: {project_info.report_title}")
            self.write_log("Reading raw Axivion report...")
            raw_rows = MisraFileReader.read(raw_path)
            self.write_log(f"Raw rows loaded: {len(raw_rows)}")
            self.write_log("Reading previous rated report...")
            rated_rows = MisraFileReader.read(rated_path)
            self.write_log(f"Rated rows loaded: {len(rated_rows)}")
            mapper = ComponentMapper(mapping_path)
            self.write_log(f"Component mapping loaded: {len(mapper.mapping)} keywords")
            migrator = MisraRatingMigrator(line_delta=delta, component_mapper=mapper)
            self.write_log(f"Migrating ratings (+/- {delta} lines), excluding Gen/ and src_gen/ folders...")
            report_rows, new_rows, lost_rows, log_rows, stats = migrator.migrate(raw_rows, rated_rows)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            xlsx_out = os.path.join(out_folder, f"{base}_{timestamp}.xlsx")
            csv_out = os.path.join(out_folder, f"{base}_{timestamp}.csv")
            self.write_log("Writing official-format Excel report...")
            MisraReportWriter(project_info).write(xlsx_out, report_rows, new_rows, lost_rows, log_rows, stats)
            self.write_log("Writing CSV copy of Report sheet...")
            self.write_csv(csv_out, report_rows)
            self.progress.stop()
            reviews, review_counts, _, _ = RatingQualityAnalyzer.analyze(report_rows)
            self.write_log(f"Rating review: {review_counts['Flagged']} flagged, {review_counts['High priority']} high priority.")
            self.write_log("Migration completed.")
            self.write_log(f"Output XLSX: {xlsx_out}")
            self.write_log(f"Output CSV : {csv_out}")
            self.write_log(f"Raw Gen/... filtered: {stats.filtered_generated_raw}")
            self.write_log(f"Rated Gen/... filtered: {stats.filtered_generated_rated}")
            self.write_log(f"Exact matches: {stats.exact_matches}")
            self.write_log(f"Line-moved matches: {stats.line_moved_matches}")
            self.write_log(f"New violations: {stats.new_violations}")
            self.write_log(f"Lost/resolved violations: {stats.lost_violations}")
            messagebox.showinfo("Migration completed", f"Report generated:\n{xlsx_out}\n\nCSV copy:\n{csv_out}")
        except Exception as exc:
            self.progress.stop()
            self.write_log("ERROR: " + str(exc))
            self.write_log(traceback.format_exc())
            messagebox.showerror("Migration failed", str(exc))

    @staticmethod
    def write_csv(path: str, rows: List[Dict[str, Any]]) -> None:
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=OFFICIAL_COLUMNS)
            writer.writeheader()
            for row in rows:
                writer.writerow({col: row.get(col, "") for col in OFFICIAL_COLUMNS})


def main():
    if not TK_AVAILABLE:
        raise RuntimeError("Tkinter is not available. On Windows, use the standard Python installer with Tcl/Tk enabled.")
    app = MisraGui()
    app.mainloop()


if __name__ == "__main__":
    main()
