import json
import os
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

EXCEL_PATH = "nasos_baza.xlsx"
DEFAULT_ROWS_JSON = "default_rows.json"
MAIN_SHEET = "Xonadonlar"
INQUIRY_SHEET = "Aniqlashtirish"

HEADERS = [
    "id",
    "street",
    "full_name",
    "phone_1",
    "phone_2",
    "debt",
    "telegram_id",
    "last_paid",
    "role",
]

INQUIRY_HEADERS = [
    "created_at",
    "telegram_id",
    "tg_username",
    "phone",
    "street",
    "note",
    "status",
]

COMMON_STREETS = [
    "Navbahor ko'chasi",
    "Jahongirlar ko'chasi",
    "Porloq ko'chasi",
    "Sardorlar ko'chasi",
]


def load_default_rows(json_path: str = DEFAULT_ROWS_JSON) -> list[list]:
    if not os.path.exists(json_path):
        return []

    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    if not isinstance(data, list):
        return []

    rows: list[list] = []
    for idx, item in enumerate(data, start=1):
        if isinstance(item, dict):
            rows.append([
                item.get("id", idx),
                str(item.get("street", "") or "").strip(),
                str(item.get("full_name", "") or "").strip(),
                str(item.get("phone_1", "") or "").strip(),
                str(item.get("phone_2", "") or "").strip(),
                _parse_debt(item.get("debt", 0)),
                str(item.get("telegram_id", "") or "").strip(),
                str(item.get("last_paid", "") or "").strip(),
                str(item.get("role", "resident") or "resident").strip() or "resident",
            ])
        elif isinstance(item, list):
            padded = list(item[: len(HEADERS)]) + [""] * max(0, len(HEADERS) - len(item))
            if not padded[0]:
                padded[0] = idx
            padded[5] = _parse_debt(padded[5])
            if not padded[8]:
                padded[8] = "resident"
            rows.append(padded)

    return rows


def style_workbook(wb):
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, bold=False, color="111111")
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    debt_highlight_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    debt_font = Font(name="Calibri", size=11, bold=True, color="9C0006")

    thin_side = Side(border_style="thin", color="D9D9D9")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for ws in wb.worksheets:
        if ws.max_row < 1 or ws.max_column < 1:
            continue

        ws.freeze_panes = "A2"
        last_col_letter = get_column_letter(ws.max_column)
        ws.auto_filter.ref = f"A1:{last_col_letter}{ws.max_row}"

        ws.row_dimensions[1].height = 26
        headers = {}
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = cell_border
            headers[col_idx] = str(cell.value or "").strip()

        debt_col_idx = next((idx for idx, name in headers.items() if name == "debt"), None)

        for row_idx in range(2, ws.max_row + 1):
            ws.row_dimensions[row_idx].height = 21
            row_debt = _parse_debt(ws.cell(row=row_idx, column=debt_col_idx).value) if debt_col_idx else 0
            row_fill = zebra_fill if row_idx % 2 == 0 else None

            for col_idx in range(1, ws.max_column + 1):
                col_name = headers.get(col_idx, "")
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = body_font
                cell.border = cell_border
                if row_fill:
                    cell.fill = row_fill

                if col_name == "debt":
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0"
                    if row_debt > 0:
                        cell.fill = debt_highlight_fill
                        cell.font = debt_font
                elif col_name in ("id", "role", "last_paid", "status"):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.number_format = "@"
                elif col_name in ("phone_1", "phone_2", "phone", "telegram_id"):
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    cell.number_format = "@"
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row_idx in range(1, ws.max_row + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                text = "" if val is None else str(val)
                if headers.get(col_idx) == "debt" and row_idx > 1:
                    parsed = _parse_debt(val)
                    text = f"{parsed:,}"
                max_len = max(max_len, len(text))

            ws.column_dimensions[col_letter].width = min(max(max_len + 5, 12), 45)


def _save_styled_workbook(wb):
    style_workbook(wb)
    wb.save(EXCEL_PATH)


def normalize_phone(phone: str | int | float | None) -> str:
    if phone is None:
        return ""

    raw = str(phone).strip()
    if not raw:
        return ""
    if raw.endswith(".0"):
        raw = raw[:-2]

    digits = "".join(ch for ch in raw if ch.isdigit())
    if not digits:
        return ""

    if digits.startswith("00998") and len(digits) == 14:
        digits = digits[2:]

    if digits.startswith("998") and len(digits) == 12:
        return f"+{digits}"

    if len(digits) == 9:
        return f"+998{digits}"

    return f"+{digits}"


def _parse_debt(raw_value) -> int:
    if raw_value is None or str(raw_value).strip() == "":
        return 0
    try:
        return int(float(str(raw_value).replace(" ", "").strip()))
    except (ValueError, TypeError):
        return 0


def _ensure_inquiry_sheet(wb):
    if INQUIRY_SHEET not in wb.sheetnames:
        ws_inq = wb.create_sheet(title=INQUIRY_SHEET)
        ws_inq.append(INQUIRY_HEADERS)
    else:
        ws_inq = wb[INQUIRY_SHEET]
        if ws_inq.max_row < 1:
            ws_inq.append(INQUIRY_HEADERS)
    return ws_inq


def ensure_excel_exists():
    if os.path.exists(EXCEL_PATH):
        wb = load_workbook(EXCEL_PATH)
        try:
            _ensure_inquiry_sheet(wb)
            _save_styled_workbook(wb)
        finally:
            wb.close()
        return

    wb = Workbook()
    ws = wb.active
    ws.title = MAIN_SHEET
    ws.append(HEADERS)
    for row in load_default_rows():
        ws.append(row)
    _ensure_inquiry_sheet(wb)
    _save_styled_workbook(wb)
    wb.close()


def _load_sheet():
    ensure_excel_exists()
    wb = load_workbook(EXCEL_PATH)
    ws = wb[MAIN_SHEET] if MAIN_SHEET in wb.sheetnames else wb.active
    header_row = [str(cell.value).strip() if cell.value is not None else "" for cell in ws[1]]
    col_map = {name: idx + 1 for idx, name in enumerate(header_row) if name}
    return wb, ws, col_map


def find_and_link_by_phone(phone: str, telegram_id: int, preferred_street: str | None = None) -> dict | None:
    target_phone = normalize_phone(phone)
    if not target_phone:
        return None

    wb, ws, col_map = _load_sheet()
    try:
        p1_col = col_map.get("phone_1")
        p2_col = col_map.get("phone_2")
        street_col = col_map.get("street")
        name_col = col_map.get("full_name")
        debt_col = col_map.get("debt")
        tg_col = col_map.get("telegram_id")
        paid_col = col_map.get("last_paid")
        role_col = col_map.get("role")

        matched_rows = []
        for row_idx in range(2, ws.max_row + 1):
            p1 = normalize_phone(ws.cell(row=row_idx, column=p1_col).value) if p1_col else ""
            p2 = normalize_phone(ws.cell(row=row_idx, column=p2_col).value) if p2_col else ""
            if target_phone in (p1, p2):
                matched_rows.append((row_idx, p1, p2))

        if not matched_rows:
            return None

        chosen_row, p1, p2 = matched_rows[0]
        if preferred_street and street_col:
            pref_lower = preferred_street.strip().lower()
            for r_idx, r_p1, r_p2 in matched_rows:
                r_street = str(ws.cell(row=r_idx, column=street_col).value or "").strip().lower()
                if pref_lower and pref_lower in r_street:
                    chosen_row, p1, p2 = r_idx, r_p1, r_p2
                    break

        changed = False
        if tg_col and str(ws.cell(row=chosen_row, column=tg_col).value or "").strip() != str(telegram_id):
            ws.cell(row=chosen_row, column=tg_col).value = str(telegram_id)
            changed = True

        if preferred_street and street_col:
            current_street = str(ws.cell(row=chosen_row, column=street_col).value or "").strip()
            if not current_street or current_street.lower() == "navbahor ko'chasi":
                ws.cell(row=chosen_row, column=street_col).value = preferred_street.strip()
                changed = True

        if changed:
            _save_styled_workbook(wb)

        debt = _parse_debt(ws.cell(row=chosen_row, column=debt_col).value) if debt_col else 0
        street = str(ws.cell(row=chosen_row, column=street_col).value or "Ko'cha ko'rsatilmagan").strip() if street_col else "Ko'cha ko'rsatilmagan"
        full_name = str(ws.cell(row=chosen_row, column=name_col).value or "Hurmatli fuqaro").strip() if name_col else "Hurmatli fuqaro"
        last_paid = str(ws.cell(row=chosen_row, column=paid_col).value or "").strip() if paid_col else ""
        role = str(ws.cell(row=chosen_row, column=role_col).value or "resident").strip() if role_col else "resident"

        return {
            "row": chosen_row,
            "street": street,
            "full_name": full_name,
            "phone_1": p1,
            "phone_2": p2,
            "debt": debt,
            "telegram_id": telegram_id,
            "last_paid": last_paid,
            "role": role,
        }
    finally:
        wb.close()


def save_clarification_request(
    telegram_id: int,
    tg_username: str,
    phone: str,
    street: str,
    note: str = "",
) -> None:
    ensure_excel_exists()
    wb = load_workbook(EXCEL_PATH)
    try:
        ws_inq = _ensure_inquiry_sheet(wb)
        now_str = datetime.now(ZoneInfo("Asia/Tashkent")).strftime("%Y-%m-%d %H:%M")
        ws_inq.append([
            now_str,
            str(telegram_id),
            tg_username,
            normalize_phone(phone) or phone,
            street.strip(),
            note.strip(),
            "yangi",
        ])
        _save_styled_workbook(wb)
    finally:
        wb.close()


def get_debt_by_telegram_id(telegram_id: int) -> dict | None:
    wb, ws, col_map = _load_sheet()
    try:
        tg_col = col_map.get("telegram_id")
        street_col = col_map.get("street")
        name_col = col_map.get("full_name")
        p1_col = col_map.get("phone_1")
        debt_col = col_map.get("debt")
        paid_col = col_map.get("last_paid")
        role_col = col_map.get("role")

        if not tg_col:
            return None

        for row_idx in range(2, ws.max_row + 1):
            val = str(ws.cell(row=row_idx, column=tg_col).value or "").strip()
            if val == str(telegram_id):
                debt = _parse_debt(ws.cell(row=row_idx, column=debt_col).value) if debt_col else 0
                street = str(ws.cell(row=row_idx, column=street_col).value or "Ko'cha ko'rsatilmagan").strip() if street_col else "Ko'cha ko'rsatilmagan"
                full_name = str(ws.cell(row=row_idx, column=name_col).value or "Hurmatli fuqaro").strip() if name_col else "Hurmatli fuqaro"
                phone_1 = normalize_phone(ws.cell(row=row_idx, column=p1_col).value) if p1_col else ""
                last_paid = str(ws.cell(row=row_idx, column=paid_col).value or "").strip() if paid_col else ""
                role = str(ws.cell(row=row_idx, column=role_col).value or "resident").strip() if role_col else "resident"

                return {
                    "row": row_idx,
                    "street": street,
                    "full_name": full_name,
                    "phone_1": phone_1,
                    "debt": debt,
                    "telegram_id": telegram_id,
                    "last_paid": last_paid,
                    "role": role,
                }

        return None
    finally:
        wb.close()


def get_all_debtors() -> list[dict]:
    wb, ws, col_map = _load_sheet()
    try:
        tg_col = col_map.get("telegram_id")
        street_col = col_map.get("street")
        name_col = col_map.get("full_name")
        debt_col = col_map.get("debt")

        debtors = []
        for row_idx in range(2, ws.max_row + 1):
            full_name = str(ws.cell(row=row_idx, column=name_col).value or "").strip() if name_col else ""
            if not full_name:
                continue

            debt = _parse_debt(ws.cell(row=row_idx, column=debt_col).value) if debt_col else 0
            raw_tg = str(ws.cell(row=row_idx, column=tg_col).value or "").strip() if tg_col else ""
            tg_id = int(raw_tg) if raw_tg.isdigit() else None
            street = str(ws.cell(row=row_idx, column=street_col).value or "Ko'cha ko'rsatilmagan").strip() if street_col else "Ko'cha ko'rsatilmagan"

            if debt > 0:
                debtors.append({
                    "street": street,
                    "full_name": full_name,
                    "debt": debt,
                    "telegram_id": tg_id,
                })

        return debtors
    finally:
        wb.close()


def get_summary_stats() -> dict:
    wb, ws, col_map = _load_sheet()
    try:
        name_col = col_map.get("full_name")
        debt_col = col_map.get("debt")
        tg_col = col_map.get("telegram_id")
        street_col = col_map.get("street")

        total_households = 0
        linked_count = 0
        debtor_count = 0
        total_debt = 0
        streets = set()

        for row_idx in range(2, ws.max_row + 1):
            full_name = str(ws.cell(row=row_idx, column=name_col).value or "").strip() if name_col else ""
            if not full_name:
                continue
            total_households += 1

            st = str(ws.cell(row=row_idx, column=street_col).value or "").strip() if street_col else ""
            if st:
                streets.add(st)

            raw_tg = str(ws.cell(row=row_idx, column=tg_col).value or "").strip() if tg_col else ""
            if raw_tg.isdigit():
                linked_count += 1

            debt = _parse_debt(ws.cell(row=row_idx, column=debt_col).value) if debt_col else 0
            if debt > 0:
                debtor_count += 1
                total_debt += debt

        return {
            "total_households": total_households,
            "linked_count": linked_count,
            "debtor_count": debtor_count,
            "total_debt": total_debt,
            "streets_count": len(streets),
        }
    finally:
        wb.close()