import sys
import re
import argparse
import json
import numbers
import calendar
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests

from auth import get_token

BASE_DIR = Path(__file__).resolve().parent

# ======== კონფიგურაცია ========
# Excel ფაილი: <სახელი>_YYYY-MM.xlsx  (მაგ. ტაბელი_სტაციონარი_2026-01.xlsx → 2026 წლის იანვარი).
# ფაილის მითითება შეიძლება გაშვებისას:  python test.py ტაბელი_სტაციონარი_2026-02.xlsx
# თუ არ მიუთითე, გამოიყენება ქვემოთ ჩაწერილი სახელი.
DEFAULT_EXCEL_NAME = "ტაბელი_სტაციონარი_2026-01.xlsx"
SHEET_NAME = "ტაბელი"

# სვეტები (index-ით: 0 = A, 1 = B, 2 = C ...)
COL_PERSONAL_ID = 1   # B – პირადი ნომერი, იწყება #-ით (მაგ. #01003021524)
DAY_COL_START = 3     # D – თვის 1 რიცხვი; დღეების სვეტების რაოდენობა = თვის დღეები (28–31)

# ბოლო დღის შემდეგ მოდის შემაჯამებელი სვეტები. მათი პოზიცია თვეზეა დამოკიდებული:
# 31 დღე → AI, 30 დღე → AH, 28 დღე → AF ... ამიტომ ვინახავთ წანაცვლებას ბოლო დღის შემდეგ.
TOTAL_DAYS_OFFSET = 0   # სულ ნამუშევარი დღე
TOTAL_HOURS_OFFSET = 1  # სულ ნამუშევარი საათი
# დამატებითი ველები: JSON ველი → (წანაცვლება, სათაურის ნაწილი შესამოწმებლად)
EXTRA_COLS = {
    "overTime": (2, "ზეგანაკვე"),     # ზეგანაკვეთური
    "night":    (3, "ღამე"),          # ღამე
    "holiday":  (4, "დასვენების"),    # დასვენების, უქმე დღეები
    "other":    (5, "სხვა"),          # სხვა
    "salary":   (6, "ანაზღაურება"),   # გაცემული შრომის ანაზღაურება
}
HEADER_SEARCH_ROWS = 20  # სათაურებს პირველ 20 სტრიქონში ვეძებთ

PERSONAL_ID_LEN = 11  # ქართული პირადი ნომერი – 11 ციფრი
MAX_HOURS_PER_DAY = 24

# ორგანიზაციის ფიქსირებული ინფო
ORGANIZATION_ID = "af074b8b-38e0-4042-b074-307bd5c8d134"
ORG_NAME = "სს „ევექსის ჰოსპიტალები“ - კარაპს მედლაინი"
ORG_ADDRESS = "ლუბლიანას ქ. №48"
IDENTITY_CODE = "404476205"

# Type-ის კოდების mapping
TYPE_MAP = {
    "შ": 8,
    "უ/შ": 3,
    "ს/ფ": 4,
    "დ/შ": 9,
    "დ": 6,
    "გ": 7,
}

EMP_URL = "https://minwage-api.moh.gov.ge/api/TimeSheets"
PAGE_SIZE = 100
MAX_PAGES = 100  # დაცვა უსასრულო ციკლისგან
OUTPUT_FILE = BASE_DIR / "output.json"


def excel_col_name(idx):
    """0 → A, 1 → B, 26 → AA ..."""
    name = ""
    idx += 1
    while idx:
        idx, rem = divmod(idx - 1, 26)
        name = chr(65 + rem) + name
    return name


def is_empty(raw):
    return pd.isna(raw) or (isinstance(raw, str) and raw.strip() == "")


def is_number(raw):
    return isinstance(raw, numbers.Number) and not isinstance(raw, bool) and not pd.isna(raw)


def parse_args():
    parser = argparse.ArgumentParser(description="Excel ტაბელიდან output.json-ის აწყობა")
    parser.add_argument("excel", nargs="?", default=DEFAULT_EXCEL_NAME,
                        help="Excel ფაილი, მაგ. ტაბელი_სტაციონარი_2026-01.xlsx")
    parser.add_argument("--only", nargs="+", metavar="PERSONAL_ID",
                        help="მხოლოდ ამ პირადი ნომრ(ებ)ის დამუშავება (ტესტირებისთვის)")
    return parser.parse_args()


def resolve_excel_and_period(name):
    """Excel ფაილის გზა, წელი და თვე (ფაილის სახელიდან: ..._YYYY-MM.xlsx)."""
    path = Path(name)
    if not path.is_absolute():
        path = BASE_DIR / path

    m = re.fullmatch(r".+_(\d{4})-(\d{2})\.xlsx", path.name, flags=re.IGNORECASE)
    if not m:
        sys.exit(f"❌ ფაილის სახელი უნდა მთავრდებოდეს _YYYY-MM.xlsx-ით "
                 f"(მაგ. ტაბელი_სტაციონარი_2026-01.xlsx), მივიღე: {path.name}")

    year, month = int(m.group(1)), int(m.group(2))
    if not 1 <= month <= 12:
        sys.exit(f"❌ ფაილის სახელში თვე არასწორია: {month:02d} (უნდა იყოს 01–12)")

    if not path.exists():
        sys.exit(f"❌ ფაილი ვერ მოიძებნა: {path}")

    return path, year, month


def parse_personal_id(raw):
    """
    აბრუნებს (personal_id, შეცდომა).
    - (None, None)  → ეს სტრიქონი თანამშრომლის არ არის (ცარიელი / სათაური / ნუმერაცია) – ვტოვებთ
    - (pid, None)   → სწორი პირადი ნომერი
    - (None, msg)   → პირადი ნომრის მსგავსია, მაგრამ არასწორია
    """
    if is_empty(raw):
        return None, None

    if isinstance(raw, str) and raw.strip().startswith("#"):
        s = raw.strip().lstrip("#").strip()
        if s.isdigit() and len(s) == PERSONAL_ID_LEN:
            return s, None
        return None, f"არასწორი პირადი ნომერი '{raw}' (#-ის შემდეგ უნდა იყოს {PERSONAL_ID_LEN} ციფრი)"

    # #-ის გარეშე, მაგრამ პირადი ნომრის სიგრძის რიცხვი – წინა ნული შეიძლება დაკარგულია
    digits = str(int(raw)) if is_number(raw) and float(raw).is_integer() else str(raw).strip()
    if digits.isdigit() and len(digits) >= 9:
        return None, f"პირადი ნომერი '{raw}' #-ის გარეშეა (უნდა იყოს მაგ. #01001012345)"

    return None, None  # სათაური ან სვეტების ნუმერაცია – თანამშრომლის სტრიქონი არ არის


def parse_day_cell(raw):
    """
    აბრუნებს (cell_type, value, შეცდომა).
    - (None, None, None) → ცარიელი უჯრა ან 0 საათი – დღე არ იწერება
    """
    if is_empty(raw):
        return None, None, None

    if isinstance(raw, str):
        s = raw.strip()
        if s in TYPE_MAP:
            return TYPE_MAP[s], None, None
        try:
            hours = float(s.replace(",", "."))
        except ValueError:
            return None, None, f"უცნობი მნიშვნელობა '{s}' (დაშვებულია: საათების რიცხვი ან {', '.join(TYPE_MAP)})"
    elif is_number(raw):
        hours = float(raw)
    else:
        return None, None, f"უცნობი ტიპის მნიშვნელობა '{raw}' ({type(raw).__name__})"

    if not hours.is_integer():
        return None, None, f"საათი მთელი რიცხვი არ არის: {hours}"
    hours = int(hours)
    if hours < 0 or hours > MAX_HOURS_PER_DAY:
        return None, None, f"საათების რაოდენობა არასწორია: {hours} (უნდა იყოს 0–{MAX_HOURS_PER_DAY})"
    if hours == 0:
        return None, None, None

    return 0, hours, None


def parse_number(raw):
    """რიცხვითი ველი (ჯამები, ზეგანაკვეთური, ანაზღაურება...). აბრუნებს (მნიშვნელობა, შეცდომა)."""
    if is_empty(raw):
        return None, None
    if isinstance(raw, str):
        try:
            raw = float(raw.strip().replace(",", "."))
        except ValueError:
            return None, f"რიცხვი არ არის: '{raw}'"
    if not is_number(raw):
        return None, f"რიცხვი არ არის: '{raw}'"
    value = float(raw)
    if value < 0:
        return None, f"უარყოფითი მნიშვნელობა: {value}"
    return (int(value) if value.is_integer() else round(value, 2)), None


def get_layout(year, month):
    """სვეტების განლაგება კონკრეტული თვისთვის (დღეების რაოდენობის მიხედვით)."""
    days_in_month = calendar.monthrange(year, month)[1]
    after_last_day = DAY_COL_START + days_in_month
    return {
        "days_in_month": days_in_month,
        "day_cols": list(range(DAY_COL_START, after_last_day)),
        "total_days": after_last_day + TOTAL_DAYS_OFFSET,
        "total_hours": after_last_day + TOTAL_HOURS_OFFSET,
        "extras": {field: (after_last_day + off, label) for field, (off, label) in EXTRA_COLS.items()},
    }


def check_layout(df, year, month, layout):
    """ამოწმებს, რომ Excel-ის ფორმატი მოსალოდნელია. აბრუნებს შეცდომების სიას."""
    errors = []
    top = df.iloc[:HEADER_SEARCH_ROWS]
    day_cols = layout["day_cols"]
    n = layout["days_in_month"]

    last_col = max([layout["total_hours"]] + [c for c, _ in layout["extras"].values()])
    if df.shape[1] <= last_col:
        return [f"ფაილში მხოლოდ {df.shape[1]} სვეტია, {month:02d} თვისთვის საჭიროა მინიმუმ "
                f"{last_col + 1} (სვეტამდე {excel_col_name(last_col)}) – ფორმატი არ ემთხვევა"]

    # დღეების ნუმერაცია: D-დან 1..n (n = თვის დღეები)
    found_days = any(
        all(is_number(row.iloc[c]) and int(row.iloc[c]) == d for d, c in enumerate(day_cols, start=1))
        for _, row in top.iterrows()
    )
    if not found_days:
        errors.append(f"სათაურში ვერ ვიპოვე დღეების ნუმერაცია 1–{n} სვეტებში "
                      f"{excel_col_name(day_cols[0])}–{excel_col_name(day_cols[-1])}")

    # ჯამების და დამატებითი სვეტების სათაურები (ბოლო დღის შემდეგ)
    expected = {layout["total_days"]: "დღე", layout["total_hours"]: "საათი"}
    expected.update({c: label for c, label in layout["extras"].values()})
    for col, label in expected.items():
        texts = [str(v) for v in top.iloc[:, col] if isinstance(v, str)]
        if not any(label in t for t in texts):
            errors.append(f"სვეტ {excel_col_name(col)}-ის სათაურში ვერ ვიპოვე '{label}' – ფორმატი შეიცვალა?")

    # საანგარიშო პერიოდი უნდა ემთხვეოდეს ფაილის სახელს
    for _, row in top.iterrows():
        if isinstance(row.iloc[0], str) and "საანგარიშო პერიოდი" in row.iloc[0]:
            dates = [v for v in row.iloc[1:] if isinstance(v, (datetime, pd.Timestamp))]
            for d in dates:
                if (d.year, d.month) != (year, month):
                    errors.append(f"საანგარიშო პერიოდი ({d:%Y-%m-%d}) არ ემთხვევა ფაილის სახელს ({year}-{month:02d})")
            break

    return errors


def read_excel(excel_file, year, month):
    """Excel-ის წაკითხვა და შემოწმება. აბრუნებს (rows, errors)."""
    try:
        df = pd.read_excel(excel_file, sheet_name=SHEET_NAME, header=None, dtype=object)
    except ValueError:
        return [], [f"Excel-ში ვერ ვიპოვე ფურცელი '{SHEET_NAME}'"]

    layout = get_layout(year, month)
    errors = check_layout(df, year, month, layout)
    if errors:
        return [], errors

    rows = []
    seen_ids = {}

    for row_index, row in df.iterrows():
        excel_row = row_index + 1  # Excel-ის სტრიქონის ნომერი

        personal_id, pid_error = parse_personal_id(row.iloc[COL_PERSONAL_ID])
        if pid_error:
            errors.append(f"სტრიქონი {excel_row}, სვეტი {excel_col_name(COL_PERSONAL_ID)}: {pid_error}")
            continue
        if personal_id is None:
            continue

        where = f"სტრიქონი {excel_row} (პირადი {personal_id})"

        if personal_id in seen_ids:
            errors.append(f"{where}: პირადი ნომერი მეორდება (პირველად – სტრიქონი {seen_ids[personal_id]})")
            continue
        seen_ids[personal_id] = excel_row

        cells = []
        total_hours = 0
        total_days = 0  # მხოლოდ ნამუშევარი (საათიანი) დღეები

        for day, col_idx in enumerate(layout["day_cols"], start=1):
            cell_type, value, cell_error = parse_day_cell(row.iloc[col_idx])
            if cell_error:
                errors.append(f"{where}, უჯრა {excel_col_name(col_idx)}{excel_row} ({day} რიცხვი): {cell_error}")
                continue
            if cell_type is None:
                continue

            cells.append({
                "type": cell_type,
                "value": value,
                "date": f"{year}-{month:02d}-{day:02d}T00:00:00",
            })
            if cell_type == 0:
                total_hours += value
                total_days += 1

        # Excel-ის ჯამები უნდა ემთხვეოდეს დათვლილს
        for col, label, calc in ((layout["total_days"], "დღე", total_days),
                                 (layout["total_hours"], "საათი", total_hours)):
            excel_val, num_error = parse_number(row.iloc[col])
            cell_ref = f"{excel_col_name(col)}{excel_row}"
            if num_error:
                errors.append(f"{where}, უჯრა {cell_ref} (სულ {label}): {num_error}")
            elif excel_val != calc:
                errors.append(f"{where}, უჯრა {cell_ref}: Excel-ში სულ {label} = {excel_val}, "
                              f"დღეებიდან დაითვალა {calc}")

        extras = {}
        for field, (col, label) in layout["extras"].items():
            value, num_error = parse_number(row.iloc[col])
            if num_error:
                errors.append(f"{where}, უჯრა {excel_col_name(col)}{excel_row} ({label}): {num_error}")
            extras[field] = value

        rows.append({
            "excel_row": excel_row,
            "personal_id": personal_id,
            "cells": cells,
            "total_days": total_days,
            "total_hours": total_hours,
            "extras": extras,
        })

    return rows, errors


def fetch_all_employees(headers, year, month, log=print):
    employees = []
    seen_first = set()

    for page_index in range(1, MAX_PAGES + 1):
        params = {
            "pageIndex": page_index,
            "pageSize": PAGE_SIZE,
            "year": year,
            "month": month,
            "OrganizationIds": ORGANIZATION_ID,
        }
        resp = requests.get(EMP_URL, params=params, headers=headers, timeout=30)
        resp.raise_for_status()
        page = resp.json()["data"]

        if not page:
            break

        # თუ სერვერი pageIndex-ს უგულებელყოფს და იგივე გვერდს აბრუნებს – ვჩერდებით
        first_key = json.dumps(page[0], sort_keys=True, ensure_ascii=False)
        if first_key in seen_first:
            log("⚠ სერვერმა იგივე გვერდი დააბრუნა – ვჩერდები")
            break
        seen_first.add(first_key)

        employees.extend(page)
        log(f"📄 გვერდი {page_index}: {len(page)} თანამშრომელი (სულ {len(employees)})")

        if len(page) < PAGE_SIZE:
            break  # ბოლო გვერდი იყო

    return employees


def build_record(emp, row, year, month):
    return {
        "id": "",
        "contractId": emp["contractId"],
        "contractStartDate": emp["contractStartDate"],
        "contractEndDate": None,
        "departmentName": None,
        "identityCode": IDENTITY_CODE,
        "organizationId": ORGANIZATION_ID,
        "name": ORG_NAME,
        "address": ORG_ADDRESS,
        "position": emp["position"],
        "positionName": emp["positionName"],
        "personalId": emp["personalId"],
        "firstName": emp["firstName"],
        "lastName": emp["lastName"],
        "totalDays": row["total_days"],
        "totalHours": row["total_hours"],
        "overTime": row["extras"]["overTime"],
        "night": row["extras"]["night"],
        "holiday": row["extras"]["holiday"],
        "other": row["extras"]["other"],
        "salary": row["extras"]["salary"],
        "year": str(year),
        "month": str(month),
        "isFullyFilled": None,
        "submitted": False,
        "submittionDate": None,
        "cells": row["cells"],
        "comments": [],
    }


def match_rows(rows, employees, year, month):
    """
    Excel-ის სტრიქონების დაკავშირება პორტალის თანამშრომლებთან.
    აბრუნებს (records, not_found, empty, errors).
    თუ ერთ პირად ნომერზე პორტალზე რამდენიმე კონტრაქტია – შეცდომაა (ვერ ვხვდებით, რომელია სწორი).
    """
    by_pid = {}
    for e in employees:
        lst = by_pid.setdefault(e["personalId"], [])
        if all(x["contractId"] != e["contractId"] for x in lst):
            lst.append(e)

    records, not_found, empty, errors = [], [], [], []
    for row in rows:
        cands = by_pid.get(row["personal_id"], [])
        if not cands:
            not_found.append(row)
        elif len(cands) > 1:
            listed = "; ".join(f"{e['positionName']} (contractId {e['contractId']})" for e in cands)
            errors.append(f"სტრიქონი {row['excel_row']} (პირადი {row['personal_id']}): პორტალზე {len(cands)} "
                          f"კონტრაქტია – {listed}. დატოვე პორტალზე მხოლოდ სწორი და გაუშვი თავიდან.")
        elif not row["cells"]:
            empty.append(row)
        else:
            records.append(build_record(cands[0], row, year, month))
    return records, not_found, empty, errors


def main():
    args = parse_args()
    excel_file, year, month = resolve_excel_and_period(args.excel)
    print(f"📂 ფაილი: {excel_file.name}  →  {year} წელი, {month:02d} თვე")

    # 1) ჯერ Excel-ის შემოწმება – შეცდომის შემთხვევაში სერვერს საერთოდ არ მივმართავთ
    rows, errors = read_excel(excel_file, year, month)
    if errors:
        print(f"\n❌ Excel-ში ნაპოვნია {len(errors)} შეცდომა. output.json არ შეიქმნა:")
        for e in errors:
            print("   -", e)
        sys.exit(1)
    print(f"✅ Excel შემოწმდა: {len(rows)} თანამშრომელი, ჯამები ემთხვევა")

    if args.only:
        wanted = {pid.strip().lstrip("#") for pid in args.only}
        missing = wanted - {r["personal_id"] for r in rows}
        if missing:
            sys.exit(f"❌ Excel-ში ვერ მოიძებნა: {', '.join(sorted(missing))}")
        rows = [r for r in rows if r["personal_id"] in wanted]
        print(f"🎯 მხოლოდ {len(rows)} თანამშრომელი: {', '.join(sorted(wanted))}")

    # 2) სამინისტროს სისტემიდან თანამშრომლების სია
    headers = {
        "Authorization": f"Bearer {get_token()}",
        "Accept": "application/json",
    }
    employees = fetch_all_employees(headers, year, month)
    print(f"👥 სისტემიდან ჩამოიტვირთა {len(employees)} თანამშრომელი")

    # 3) ჩანაწერების აწყობა
    records, not_found, empty, match_errors = match_rows(rows, employees, year, month)
    if match_errors:
        print(f"\n❌ ერთ პირად ნომერზე რამდენიმე კონტრაქტი ({len(match_errors)}). output.json არ შეიქმნა:")
        for e in match_errors:
            print("   -", e)
        sys.exit(1)

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)

    # ======== შეჯამება ========
    print("\n" + "=" * 50)
    print(f"✅ output.json-ში ჩაიწერა: {len(records)} თანამშრომელი")
    if empty:
        print(f"ℹ ცარიელი სტრიქონი (დღეები არ აქვს), გამოტოვდა: {len(empty)}")
        for r in empty:
            print(f"   - სტრიქონი {r['excel_row']}: {r['personal_id']}")
    if not_found:
        print(f"⚠ სისტემაში ვერ მოიძებნა, გამოტოვდა: {len(not_found)}")
        for r in not_found:
            print(f"   - სტრიქონი {r['excel_row']}: {r['personal_id']}")


if __name__ == "__main__":
    main()
