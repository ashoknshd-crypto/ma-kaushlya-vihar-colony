import datetime
import glob
import io
import os
import re
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

BLOCK_ORDER = ["A", "B", "C", "D", "E", "EWS", "F", "G", "H"]
MASTER_EXCEL_FILENAME = "Colony_Master_Database.xlsx"

STANDARD_HEADERS = [
    "SL",
    "FLAT NO.",
    "FLAT OWNER",
    "OWNER MOBILE",
    "RENTER (FAMILY)",
    "NO. OF FAMILY",
    "FAMILY MOBILE",
    "RENTER (BACHELOR)",
    "BACHELOR MOBILE",
    "NO. OF BACHELOR",
    "MAIN. BY OWNER",
    "MAIN. BY RENTER",
    "PETS",
    "CAR",
    "BIKE",
    "OCCUPANCY",
    "MAINT. AMOUNT",
    "MAINT. STATUS",
    "PENDING MONTHS",
    "PAID DATE",
    "PAYMENT MODE",
    "REMARKS",
]


def _clean_str(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _clean_int(val: Any, default: int = 0) -> int:
    if val is None or val == "":
        return default
    if isinstance(val, (int, float)):
        return int(val)
    s = str(val).strip()
    m = re.match(r"^(\d{1,3})\b", s)
    if m:
        return int(m.group(1))
    return default


def _looks_like_phone(val: str) -> bool:
    return bool(re.search(r"[6-9]\d{9}", re.sub(r"[^\d]", "", val)))


def _looks_like_small_count(val: str) -> bool:
    return bool(re.match(r"^\d{1,2}(\s*\(.*\))?$", val.strip()))


def _infer_block_from_filename(filename: str) -> str:
    base = os.path.basename(filename).upper()
    if "EWS" in base:
        return "EWS"
    m = re.search(r"\b([A-H])\s*BLOCK\b", base)
    if m:
        return m.group(1)
    m2 = re.search(r"\b([A-H])\b", base)
    if m2:
        return m2.group(1)
    return "OTHER"


def _infer_floor(flat_no: str, current_floor: int) -> int:
    m = re.search(r"-(\d)\d{2}", flat_no)
    if m:
        return int(m.group(1))
    return current_floor or 1


def _is_note_text(text: str) -> bool:
    if not text:
        return False
    u = text.upper()
    note_markers = (
        "FROM ",
        "VACANT",
        "RESIDING",
        "AUTO",
        "PENDING",
        "MAINTENANCE",
        "LAST ",
        "MONTH",
        "LIVING",
        "SHIFT",
        "EMPTY",
    )
    if any(marker in u for marker in note_markers):
        return True
    # Non-ASCII (e.g. Hindi/Devanagari remarks written in renter column)
    if any(ord(ch) > 127 for ch in text):
        return True
    return False


def _infer_occupancy(
    owner: str,
    renter_family: str,
    family_count: int,
    family_mobile: str,
    renter_bachelor: str,
    bachelor_count: int,
    bachelor_mobile: str,
    main_by_owner: str,
    main_by_renter: str,
) -> str:
    owner_u = owner.upper().strip()
    if owner_u == "VACANT":
        return "VACANT"
    if owner_u == "PENDING":
        return "PENDING"

    has_bachelor_info = (
        bachelor_count > 0
        or bool(bachelor_mobile.strip())
        or (bool(renter_bachelor.strip()) and not _is_note_text(renter_bachelor))
    )
    if has_bachelor_info:
        return "BACHELOR"

    has_family_renter = bool(renter_family.strip()) and not _is_note_text(renter_family)
    if has_family_renter or bool(family_mobile.strip()) or "RENTER" in main_by_renter.upper():
        return "RENTER_FAMILY"

    return "OWNER"


def _find_header_columns(ws) -> Tuple[int, Dict[str, int]]:
    """Find the header row and map logical field names to 1-based column indices."""
    for r in range(1, min(10, ws.max_row + 1)):
        row_vals = [_clean_str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        row_upper = [v.upper() for v in row_vals]
        if "SL" in row_upper and any("FLAT" in v for v in row_upper):
            col_map: Dict[str, int] = {}
            mobile_cols: List[int] = []
            for idx, hdr in enumerate(row_upper, start=1):
                if hdr == "SL":
                    col_map["sl"] = idx
                elif "FLAT NO" in hdr:
                    col_map["flat_no"] = idx
                elif "FLAT OWNER" in hdr or hdr == "OWNER":
                    col_map["flat_owner"] = idx
                elif "RENTER" in hdr and "FAMILY" in hdr:
                    col_map["renter_family"] = idx
                elif "NO." in hdr and "FAM" in hdr:
                    col_map["no_of_family"] = idx
                elif "RENTER" in hdr and "BACH" in hdr:
                    col_map["renter_bachelor"] = idx
                elif "NO." in hdr and "BACH" in hdr:
                    col_map["no_of_bachelor"] = idx
                elif "MAIN" in hdr and "OWNER" in hdr:
                    col_map["main_by_owner"] = idx
                elif "MAIN" in hdr and "RENTER" in hdr:
                    col_map["main_by_renter"] = idx
                elif hdr in ("PETS", "PET", "ANIMAL"):
                    col_map["pets"] = idx
                elif hdr == "CAR":
                    col_map["car"] = idx
                elif hdr == "BIKE":
                    col_map["bike"] = idx
                elif "OWNER MOBILE" in hdr:
                    col_map["owner_mobile"] = idx
                elif "FAMILY MOBILE" in hdr:
                    col_map["family_mobile"] = idx
                elif "BACHELOR MOBILE" in hdr:
                    col_map["bachelor_mobile"] = idx
                elif "MOBILE" in hdr:
                    mobile_cols.append(idx)
                elif hdr == "OCCUPANCY":
                    col_map["occupancy_type"] = idx
                elif "MAINT. AMOUNT" in hdr:
                    col_map["maintenance_amount"] = idx
                elif "MAINT. STATUS" in hdr:
                    col_map["maintenance_status"] = idx
                elif "PENDING MONTHS" in hdr:
                    col_map["pending_months"] = idx
                elif "PAID DATE" in hdr:
                    col_map["paid_date"] = idx
                elif "PAYMENT MODE" in hdr:
                    col_map["payment_mode"] = idx
                elif "REMARKS" in hdr:
                    col_map["remarks"] = idx

            # Map the three "MOBILE NO." columns in order: Owner, Renter Family, Bachelor
            if "owner_mobile" not in col_map and len(mobile_cols) >= 1:
                col_map["owner_mobile"] = mobile_cols[0]
            if "family_mobile" not in col_map and len(mobile_cols) >= 2:
                col_map["family_mobile"] = mobile_cols[1]
            if "bachelor_mobile" not in col_map and len(mobile_cols) >= 3:
                col_map["bachelor_mobile"] = mobile_cols[2]

            return r, col_map

    raise ValueError("Could not find SL / FLAT NO. header row in Excel sheet.")


def parse_excel_workbook(
    file_source: Any,
    block_hint: Optional[str] = None,
    default_amount: int = 500,
    billing_month: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """Parse an Excel workbook (path or BytesIO) into normalized flat dicts."""
    if billing_month is None:
        billing_month = datetime.date.today().strftime("%Y-%m")

    wb = openpyxl.load_workbook(file_source, data_only=True)
    records: List[Dict[str, Any]] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        try:
            hdr_row, col_map = _find_header_columns(ws)
        except ValueError:
            continue

        block = block_hint
        if not block:
            s_up = sheet_name.upper().strip()
            if s_up.startswith("BLOCK-"):
                block = s_up.split("BLOCK-", 1)[1].strip()
            elif s_up in BLOCK_ORDER:
                block = s_up
            elif isinstance(file_source, str):
                block = _infer_block_from_filename(file_source)
            else:
                block = "A"

        current_floor = 1
        for r in range(hdr_row + 1, ws.max_row + 1):
            row_first = _clean_str(ws.cell(r, 1).value)
            if "FLOOR" in row_first.upper():
                m_floor = re.search(r"(\d+)\s*(ST|ND|RD|TH)?\s*FLOOR", row_first.upper())
                if m_floor:
                    current_floor = int(m_floor.group(1))
                continue

            sl_raw = ws.cell(r, col_map.get("sl", 1)).value
            flat_no = _clean_str(ws.cell(r, col_map.get("flat_no", 2)).value)

            # Skip blank, repeated headers, and bottom summary rows
            if not flat_no or flat_no.upper() in ("FLAT NO.", "TOTAL", "OWNER", "BACHELOR"):
                continue
            if not isinstance(sl_raw, (int, float)) and not re.match(r"^[A-Z]+-\d+$", flat_no, re.I):
                continue

            sl = _clean_int(sl_raw, len(records) + 1)
            floor = _infer_floor(flat_no, current_floor)

            def val(key: str) -> str:
                c = col_map.get(key)
                return _clean_str(ws.cell(r, c).value) if c else ""

            flat_owner = val("flat_owner")
            owner_mobile = val("owner_mobile")
            renter_family = val("renter_family")
            no_of_family_raw = val("no_of_family")
            family_mobile = val("family_mobile")
            renter_bachelor = val("renter_bachelor")
            bachelor_mobile = val("bachelor_mobile")
            no_of_bachelor = _clean_int(val("no_of_bachelor"), 0)
            main_by_owner = val("main_by_owner")
            main_by_renter = val("main_by_renter")
            pets = val("pets")
            car = val("car")
            bike = val("bike")

            # Fix occasional swapped phone vs family count in source Excel (e.g., A-206, D-501, C-505)
            if _looks_like_phone(no_of_family_raw) or (
                _looks_like_small_count(family_mobile) and not _looks_like_phone(family_mobile)
            ):
                no_of_family_raw, family_mobile = family_mobile, no_of_family_raw
            no_of_family = _clean_int(no_of_family_raw, 0)

            occ_from_sheet = val("occupancy_type").upper()
            if occ_from_sheet in ("OWNER", "RENTER_FAMILY", "BACHELOR", "VACANT", "PENDING"):
                occupancy_type = occ_from_sheet
            else:
                occupancy_type = _infer_occupancy(
                    flat_owner,
                    renter_family,
                    no_of_family,
                    family_mobile,
                    renter_bachelor,
                    no_of_bachelor,
                    bachelor_mobile,
                    main_by_owner,
                    main_by_renter,
                )

            # Infer block from flat_no if ALL/mixed sheet
            rec_block = block
            if block == "ALL" or not rec_block:
                if flat_no.upper().startswith(("EWS-", "EW-")):
                    rec_block = "EWS"
                elif "-" in flat_no:
                    rec_block = flat_no.split("-", 1)[0].upper()

            existing_rem = val("remarks")
            remarks_parts = [existing_rem] if existing_rem else []
            if _is_note_text(renter_family) and renter_family not in existing_rem:
                remarks_parts.append(renter_family)
            if _is_note_text(renter_bachelor) and renter_bachelor not in existing_rem:
                remarks_parts.append(renter_bachelor)
            remarks = " | ".join(dict.fromkeys(p for p in remarks_parts if p))

            amt_str = val("maintenance_amount")
            maint_amount = _clean_int(amt_str, 0 if occupancy_type == "VACANT" else default_amount)

            status_str = val("maintenance_status").upper()
            if status_str in ("PAID", "PENDING", "EXEMPT"):
                maint_status = status_str
            elif occupancy_type == "VACANT":
                maint_status = "EXEMPT"
            else:
                maint_status = "PENDING"

            pending_months = _clean_int(val("pending_months"), 0)
            if pending_months == 0 and "6 MONTH" in (remarks + " " + renter_bachelor).upper():
                pending_months = 6
            elif pending_months == 0 and maint_status == "PENDING":
                pending_months = 1

            records.append(
                {
                    "block": rec_block,
                    "floor": floor,
                    "sl": sl,
                    "flat_no": flat_no.upper(),
                    "flat_owner": flat_owner,
                    "owner_mobile": owner_mobile,
                    "renter_family": renter_family,
                    "no_of_family": no_of_family,
                    "family_mobile": family_mobile,
                    "renter_bachelor": renter_bachelor,
                    "bachelor_mobile": bachelor_mobile,
                    "no_of_bachelor": no_of_bachelor,
                    "main_by_owner": main_by_owner,
                    "main_by_renter": main_by_renter,
                    "pets": pets,
                    "car": car,
                    "bike": bike,
                    "occupancy_type": occupancy_type,
                    "maintenance_amount": maint_amount,
                    "maintenance_status": maint_status,
                    "pending_months": pending_months,
                    "billing_month": billing_month,
                    "paid_date": val("paid_date"),
                    "payment_mode": val("payment_mode"),
                    "remarks": remarks,
                }
            )

    return records


def load_workspace_excels(
    workspace_dir: str, default_amount: int = 500, billing_month: Optional[str] = None
) -> List[Dict[str, Any]]:
    """Load all original block .xlsx files present in workspace_dir."""
    all_records: List[Dict[str, Any]] = []
    files = sorted(glob.glob(os.path.join(workspace_dir, "*.xlsx")))
    for fpath in files:
        base = os.path.basename(fpath)
        if base.startswith("~$") or base == MASTER_EXCEL_FILENAME or base.endswith(".tmp.xlsx"):
            continue
        block_hint = _infer_block_from_filename(fpath)
        recs = parse_excel_workbook(
            fpath,
            block_hint=block_hint,
            default_amount=default_amount,
            billing_month=billing_month,
        )
        all_records.extend(recs)
    return all_records


def _write_summary_sheet(
    wb: openpyxl.Workbook,
    ordered_blocks: List[str],
    grouped: Dict[str, List[Dict[str, Any]]],
    colony_name: str,
) -> None:
    ws = wb.create_sheet(title="SUMMARY", index=0)
    headers = [
        "BLOCK",
        "TOTAL FLATS",
        "OCCUPIED",
        "VACANT",
        "OWNER",
        "RENTER FAMILY",
        "BACHELOR",
        "MAINT. PAID",
        "COLLECTED (₹)",
        "MAINT. PENDING",
        "PENDING DUE (₹)",
    ]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.cell(1, 1, f"{colony_name} — SUMMARY").font = Font(color="0F172A", bold=True, size=12)
    ws.row_dimensions[1].height = 24

    hdr_fill = PatternFill("solid", fgColor="134E4A")
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    for c_idx, h in enumerate(headers, start=1):
        c = ws.cell(2, c_idx, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    totals = [0] * 10
    for r_idx, blk in enumerate(ordered_blocks, start=3):
        b_flats = grouped[blk]
        total = len(b_flats)
        vacant = sum(1 for f in b_flats if f.get("occupancy_type") == "VACANT")
        occ = total - vacant
        owner = sum(1 for f in b_flats if f.get("occupancy_type") == "OWNER")
        rfam = sum(1 for f in b_flats if f.get("occupancy_type") == "RENTER_FAMILY")
        bach = sum(1 for f in b_flats if f.get("occupancy_type") == "BACHELOR")
        paid_c = sum(1 for f in b_flats if f.get("maintenance_status") == "PAID")
        coll = sum(int(f.get("maintenance_amount") or 0) for f in b_flats if f.get("maintenance_status") == "PAID")
        pend_c = sum(1 for f in b_flats if f.get("maintenance_status") == "PENDING")
        due = sum(
            int(f.get("maintenance_amount") or 0) * max(1, int(f.get("pending_months") or 1))
            for f in b_flats
            if f.get("maintenance_status") == "PENDING"
        )
        vals = [blk, total, occ, vacant, owner, rfam, bach, paid_c, coll, pend_c, due]
        for idx, v in enumerate(vals, start=1):
            ws.cell(r_idx, idx, v).alignment = Alignment(horizontal="center" if idx > 1 else "left")
            if idx > 1:
                totals[idx - 2] += v

    tot_row = len(ordered_blocks) + 3
    tot_fill = PatternFill("solid", fgColor="E2E8F0")
    tot_font = Font(bold=True)
    for idx, v in enumerate(["TOTAL"] + totals, start=1):
        c = ws.cell(tot_row, idx, v)
        c.fill = tot_fill
        c.font = tot_font
        c.alignment = Alignment(horizontal="center" if idx > 1 else "left")

    for idx, w in enumerate([12, 13, 11, 10, 10, 15, 11, 13, 16, 15, 16], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w


def write_excel_atomic(target_path: str, data: bytes) -> None:
    """Atomically write .xlsx bytes without leaving partial files."""
    parent = os.path.dirname(os.path.abspath(target_path))
    os.makedirs(parent, exist_ok=True)
    tmp_path = f"{target_path}.tmp.xlsx"
    with open(tmp_path, "wb") as f:
        f.write(data)
    try:
        os.replace(tmp_path, target_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def export_flats_to_excel(
    flats: List[Dict[str, Any]], block_filter: str = "ALL", colony_name: str = "Colony Flat & Maintenance Sheet"
) -> bytes:
    """Export flats to a styled multi-sheet (or single-sheet) .xlsx file in memory."""
    wb = openpyxl.Workbook()
    # Remove default sheet after creating block sheets
    default_ws = wb.active

    grouped: Dict[str, List[Dict[str, Any]]] = {}
    for flat in flats:
        blk = flat["block"]
        grouped.setdefault(blk, []).append(flat)

    ordered_blocks = [b for b in BLOCK_ORDER if b in grouped] + [
        b for b in sorted(grouped.keys()) if b not in BLOCK_ORDER
    ]
    if not ordered_blocks:
        ordered_blocks = ["Sheet1"]
        grouped["Sheet1"] = []

    hdr_fill = PatternFill("solid", fgColor="134E4A")
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    title_font = Font(color="0F172A", bold=True, size=12)

    occ_fills = {
        "OWNER": PatternFill("solid", fgColor="ECFDF5"),
        "RENTER_FAMILY": PatternFill("solid", fgColor="EFF6FF"),
        "BACHELOR": PatternFill("solid", fgColor="FEF2F2"),
        "VACANT": PatternFill("solid", fgColor="FEF9C3"),
        "PENDING": PatternFill("solid", fgColor="FFEDD5"),
    }
    paid_fill = PatternFill("solid", fgColor="DCFCE7")
    pending_fill = PatternFill("solid", fgColor="FEE2E2")

    for blk in ordered_blocks:
        sheet_title = f"BLOCK-{blk}" if blk != "Sheet1" else "Sheet1"
        ws = wb.create_sheet(title=sheet_title)
        ws.freeze_panes = "C3"

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(STANDARD_HEADERS))
        ws.cell(1, 1, f"{colony_name} — {sheet_title}").font = title_font
        ws.cell(1, 1).alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 24

        for c_idx, h_text in enumerate(STANDARD_HEADERS, start=1):
            cell = ws.cell(2, c_idx, h_text)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[2].height = 24

        blk_flats = sorted(grouped[blk], key=lambda x: (x.get("floor", 0), x.get("sl", 0), x.get("flat_no", "")))
        for r_idx, f in enumerate(blk_flats, start=3):
            row_vals = [
                f.get("sl"),
                f.get("flat_no"),
                f.get("flat_owner"),
                f.get("owner_mobile"),
                f.get("renter_family"),
                f.get("no_of_family") or "",
                f.get("family_mobile"),
                f.get("renter_bachelor"),
                f.get("bachelor_mobile"),
                f.get("no_of_bachelor") or "",
                f.get("main_by_owner"),
                f.get("main_by_renter"),
                f.get("pets"),
                f.get("car"),
                f.get("bike"),
                f.get("occupancy_type"),
                f.get("maintenance_amount"),
                f.get("maintenance_status"),
                f.get("pending_months"),
                f.get("paid_date"),
                f.get("payment_mode"),
                f.get("remarks"),
            ]
            row_fill = occ_fills.get(f.get("occupancy_type", ""), None)
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(r_idx, c_idx, val)
                cell.alignment = Alignment(vertical="center")
                if row_fill:
                    cell.fill = row_fill
                if c_idx == 18:
                    if val == "PAID":
                        cell.fill = paid_fill
                    elif val == "PENDING":
                        cell.fill = pending_fill

        widths = [5, 11, 22, 14, 22, 10, 15, 24, 15, 10, 14, 14, 8, 15, 20, 15, 13, 13, 13, 12, 12, 28]
        for idx, w in enumerate(widths, start=1):
            col_letter = openpyxl.utils.get_column_letter(idx)
            ws.column_dimensions[col_letter].width = w

    if block_filter == "ALL" and len(ordered_blocks) > 1:
        _write_summary_sheet(wb, ordered_blocks, grouped, colony_name)

    if len(wb.sheetnames) > 1 and default_ws.title in wb.sheetnames:
        wb.remove(default_ws)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
