import os
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import Workbook, load_workbook

EXCEL_PATH = "nasos_baza.xlsx"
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

DEFAULT_ROWS = [
    [1, "Navbahor ko'chasi", "Azizbek Abdullayev", "+998770768434", "+998992578434", 0, "", "", "admin"],
    [2, "Navbahor ko'chasi", "Shermetov Sanjarbek (Nasos mas'uli)", "+998992558434", "", 0, "", "", "admin"],
    [3, "Navbahor ko'chasi", "Хужаниёзов Мухтор (26-uy)", "+998957052886", "", 0, "", "2026-12-19", "admin"],
    [4, "Navbahor ko'chasi", "Sotimov G'ofur (3-uy)", "+998912223344", "", 0, "", "2026-12-01", "resident"],
    [5, "Sardorlar ko'chasi", "Tojiboyev Lutfulla (46-uy)", "+998997051464", "", 0, "", "2026-12-05", "resident"],
    [6, "Sardorlar ko'chasi", "Ulug'bekov Aslbek (46-uy)", "+998950424520", "", 0, "", "2026-12-05", "resident"],
    [7, "Sardorlar ko'chasi", "Matyaqubov Ikrom (17-uy)", "+998703601048", "", 0, "", "2026-12-20", "resident"],
    [8, "Sardorlar ko'chasi", "Razzakova Salima", "+998997189391", "", 0, "", "2026-12-01", "resident"],
    [9, "Sardorlar ko'chasi", "Ollanazarov Xurshidbek", "+998997385714", "", 0, "", "2026-12-05", "resident"],
    [10, "Sardorlar ko'chasi", "Matkarimov Egamberdi", "+998995415952", "", 0, "", "2026-12-05", "resident"],
    [11, "Sardorlar ko'chasi", "Ro'ziyev Farhod", "+998976037929", "", 0, "", "2026-12-20", "resident"],
    [12, "Sardorlar ko'chasi", "Jumaniyozov G'ulom", "+998975131186", "", 170000, "", "", "resident"],
]

COMMON_STREETS = [
    "Navbahor ko'chasi",
    "Jahongirlar ko'chasi",
    "Porloq ko'chasi",
    "Sardorlar ko'chasi",
]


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
            wb.save(EXCEL_PATH)
        finally:
            wb.close()
        return

    wb = Workbook()
    ws = wb.active
    ws.title = MAIN_SHEET
    ws.append(HEADERS)
    for row in DEFAULT_ROWS:
        ws.append(row)
    _ensure_inquiry_sheet(wb)
    wb.save(EXCEL_PATH)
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
            wb.save(EXCEL_PATH)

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
        wb.save(EXCEL_PATH)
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


def get_admin_telegram_ids() -> list[int]:
    wb, ws, col_map = _load_sheet()
    try:
        role_col = col_map.get("role")
        tg_col = col_map.get("telegram_id")
        if not role_col or not tg_col:
            return []

        admin_ids: list[int] = []
        for row_idx in range(2, ws.max_row + 1):
            role = str(ws.cell(row=row_idx, column=role_col).value or "").strip().lower()
            raw_tg = str(ws.cell(row=row_idx, column=tg_col).value or "").strip()
            if role == "admin" and raw_tg.isdigit():
                admin_id = int(raw_tg)
                if admin_id not in admin_ids:
                    admin_ids.append(admin_id)
        return admin_ids
    finally:
        wb.close()


def is_admin_in_sheet(telegram_id: int) -> bool:
    return telegram_id in get_admin_telegram_ids()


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