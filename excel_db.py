import os
from openpyxl import Workbook, load_workbook

EXCEL_PATH = "nasos_baza.xlsx"
HEADERS = ["id", "full_name", "phone_1", "phone_2", "debt", "telegram_id", "last_paid"]


def normalize_phone(phone: str | None) -> str:
    if not phone:
        return ""
    digits = "".join(ch for ch in str(phone) if ch.isdigit())
    if digits.startswith("998") and len(digits) == 12:
        return f"+{digits}"
    if len(digits) == 9:
        return f"+998{digits}"
    return f"+{digits}" if digits else ""


def _parse_debt(raw_value) -> int:
    if raw_value is None or str(raw_value).strip() == "":
        return 0
    try:
        return int(float(str(raw_value).replace(" ", "").strip()))
    except (ValueError, TypeError):
        return 0


def ensure_excel_exists():
    if os.path.exists(EXCEL_PATH):
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "Xonadonlar"
    ws.append(HEADERS)
    ws.append([1, "Сотимов Ғофур", "+998901112233", "+998901112244", 50000, "", "2026-11-10"])
    ws.append([2, "Сотимов Ғофур", "+998912223344", "", 0, "", "2026-12-01"])
    wb.save(EXCEL_PATH)
    wb.close()


def _load_sheet():
    ensure_excel_exists()
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    header_row = [str(cell.value).strip() if cell.value is not None else "" for cell in ws[1]]
    col_map = {name: idx + 1 for idx, name in enumerate(header_row) if name}
    return wb, ws, col_map


def find_and_link_by_phone(phone: str, telegram_id: int) -> dict | None:
    target_phone = normalize_phone(phone)
    if not target_phone:
        return None

    wb, ws, col_map = _load_sheet()
    try:
        p1_col = col_map.get("phone_1")
        p2_col = col_map.get("phone_2")
        name_col = col_map.get("full_name")
        debt_col = col_map.get("debt")
        tg_col = col_map.get("telegram_id")
        paid_col = col_map.get("last_paid")

        for row_idx in range(2, ws.max_row + 1):
            p1 = normalize_phone(ws.cell(row=row_idx, column=p1_col).value) if p1_col else ""
            p2 = normalize_phone(ws.cell(row=row_idx, column=p2_col).value) if p2_col else ""

            if target_phone in (p1, p2):
                if tg_col:
                    ws.cell(row=row_idx, column=tg_col).value = str(telegram_id)
                    wb.save(EXCEL_PATH)

                debt = _parse_debt(ws.cell(row=row_idx, column=debt_col).value) if debt_col else 0
                full_name = str(ws.cell(row=row_idx, column=name_col).value or "Hurmatli fuqaro").strip() if name_col else "Hurmatli fuqaro"
                last_paid = str(ws.cell(row=row_idx, column=paid_col).value or "").strip() if paid_col else ""

                return {
                    "row": row_idx,
                    "full_name": full_name,
                    "phone_1": p1,
                    "phone_2": p2,
                    "debt": debt,
                    "telegram_id": telegram_id,
                    "last_paid": last_paid,
                }

        return None
    finally:
        wb.close()


def get_debt_by_telegram_id(telegram_id: int) -> dict | None:
    wb, ws, col_map = _load_sheet()
    try:
        tg_col = col_map.get("telegram_id")
        name_col = col_map.get("full_name")
        debt_col = col_map.get("debt")
        paid_col = col_map.get("last_paid")

        if not tg_col:
            return None

        for row_idx in range(2, ws.max_row + 1):
            val = str(ws.cell(row=row_idx, column=tg_col).value or "").strip()
            if val == str(telegram_id):
                debt = _parse_debt(ws.cell(row=row_idx, column=debt_col).value) if debt_col else 0
                full_name = str(ws.cell(row=row_idx, column=name_col).value or "Hurmatli fuqaro").strip() if name_col else "Hurmatli fuqaro"
                last_paid = str(ws.cell(row=row_idx, column=paid_col).value or "").strip() if paid_col else ""

                return {
                    "row": row_idx,
                    "full_name": full_name,
                    "debt": debt,
                    "telegram_id": telegram_id,
                    "last_paid": last_paid,
                }

        return None
    finally:
        wb.close()


def get_all_debtors() -> list[dict]:
    wb, ws, col_map = _load_sheet()
    try:
        tg_col = col_map.get("telegram_id")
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

            if debt > 0:
                debtors.append({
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

        total_households = 0
        linked_count = 0
        debtor_count = 0
        total_debt = 0

        for row_idx in range(2, ws.max_row + 1):
            full_name = str(ws.cell(row=row_idx, column=name_col).value or "").strip() if name_col else ""
            if not full_name:
                continue
            total_households += 1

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
        }
    finally:
        wb.close()