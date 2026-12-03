"""
output.json-ის ჩანაწერების გაგზავნა პორტალზე.
გაშვება:  python callmethod.py      (ან ვებ-ფორმიდან – app.py იძახებს send_all-ს)
"""
import json
import time
from pathlib import Path

import requests

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_FILE = BASE_DIR / "output.json"
BACKUP_DIR = BASE_DIR / "backups"

# ველები, რომლებსაც Excel-იდან ვწერთ; დანარჩენი პორტალის ჩანაწერიდან რჩება
DATA_FIELDS = ["cells", "totalDays", "totalHours", "overTime", "night", "holiday", "other", "salary"]
REQUEST_TIMEOUT = 30  # წამი – სერვერი თუ არ პასუხობს, მეტს აღარ ველოდებით

# Endpoint-ები
ex_url = "https://minwage-api.moh.gov.ge/api/TimeSheets/getByContractId"
save_url = "https://minwage-api.moh.gov.ge/api/TimeSheets"


def send_all(items, headers, log=print):
    """
    თითოეულ ჩანაწერს წერს პორტალზე (ქმნის ან ანახლებს).
    აბრუნებს dict: succeeded, succeeded_ids, failed [(სახელი, მიზეზი)], created, updated.
    """
    succeeded, failed = [], []
    succeeded_ids = set()
    created = updated = 0

    for i, emp in enumerate(items, start=1):
        full_name = f"{emp['firstName']} {emp['lastName']}"
        log(f"➡ [{i}/{len(items)}] {full_name} ({emp['personalId']})")

        params = {"month": emp["month"], "year": emp["year"], "contractId": emp["contractId"]}

        # GET – პორტალის ტაბელი; თუ ჯერ არ არის შექმნილი – შაბლონი "id": null-ით
        try:
            get_resp = requests.get(ex_url, headers=headers, params=params, timeout=REQUEST_TIMEOUT)
        except requests.RequestException as e:
            log(f"   ❌ GET ვერ შესრულდა: {e}")
            failed.append((full_name, f"GET კავშირის შეცდომა: {e}"))
            continue

        if get_resp.status_code != 200:
            log(f"   ❌ შეცდომა GET-ში ({get_resp.status_code}): {get_resp.text[:200]}")
            failed.append((full_name, f"GET status {get_resp.status_code}"))
            continue

        try:
            current = get_resp.json()
        except ValueError:
            log("   ❌ GET პასუხი JSON არ არის")
            failed.append((full_name, "GET პასუხი JSON არ არის"))
            continue
        if isinstance(current, list):
            current = current[0] if current else None
        if not isinstance(current, dict):
            log(f"   ❌ GET-მა ტაბელი/შაბლონი არ დააბრუნა: {get_resp.text[:200]}")
            failed.append((full_name, "GET-მა ტაბელი არ დააბრუნა"))
            continue

        # დაცვა: პორტალის ჩანაწერი ზუსტად ამ თანამშრომელს და კონტრაქტს უნდა ეკუთვნოდეს
        if current.get("contractId") != emp["contractId"] or current.get("personalId") != emp["personalId"]:
            log("   ❌ GET-მა სხვა თანამშრომლის/კონტრაქტის ჩანაწერი დააბრუნა – ვტოვებ")
            failed.append((full_name, "GET პასუხი არ ემთხვევა კონტრაქტს/პირად ნომერს"))
            continue

        if current.get("submitted"):
            log("   ⚠ ტაბელი პორტალზე უკვე დადასტურებულია (submitted) – არ ვცვლი")
            failed.append((full_name, "უკვე დადასტურებულია (submitted) – პორტალი ცვლილებას არ უშვებს"))
            continue

        is_new = not current.get("id")

        # სარეზერვო ასლი: პორტალზე არსებული მდგომარეობა PUT-მდე
        BACKUP_DIR.mkdir(exist_ok=True)
        backup_file = BACKUP_DIR / (f"{emp['personalId']}_{emp['year']}-{int(emp['month']):02d}_"
                                    f"{time.strftime('%Y%m%d-%H%M%S')}.json")
        backup_file.write_text(json.dumps(current, ensure_ascii=False, indent=2), encoding="utf-8")

        # საფუძვლად ვიღებთ პორტალის ჩანაწერს და ვცვლით მხოლოდ ჩვენს მონაცემებს Excel-იდან
        payload = dict(current)
        for field in DATA_FIELDS:
            payload[field] = emp[field]
        payload["submitted"] = False
        if payload.get("comments") is None:
            payload["comments"] = []

        # PUT – არსებულის განახლება ან ("id": null) ახლის შექმნა
        try:
            put_resp = requests.put(save_url, json=payload, headers=headers, timeout=REQUEST_TIMEOUT)
        except requests.RequestException as e:
            log(f"   ❌ PUT ვერ შესრულდა: {e}")
            failed.append((full_name, f"PUT კავშირის შეცდომა: {e}"))
            continue

        if put_resp.ok:
            log(f"   ✅ {'შეიქმნა' if is_new else 'განახლდა'}")
            succeeded.append(full_name)
            succeeded_ids.add(emp["personalId"])
            if is_new:
                created += 1
            else:
                updated += 1
        else:
            log(f"   ❌ შეცდომა PUT-ში ({put_resp.status_code}): {put_resp.text[:200]}")
            failed.append((full_name, f"PUT status {put_resp.status_code}: {put_resp.text[:200]}"))

        time.sleep(1)  # მცირე დაყოვნება, რომ სერვერი არ გადაიტვირთოს

    return {"succeeded": succeeded, "succeeded_ids": succeeded_ids, "failed": failed, "created": created, "updated": updated}


def main():
    from auth import get_token

    headers = {"Authorization": f"Bearer {get_token()}", "Accept": "application/json"}
    items = json.loads(OUTPUT_FILE.read_text(encoding="utf-8"))
    result = send_all(items, headers)

    print("\n" + "=" * 50)
    print(f"✅ წარმატებით: {len(result['succeeded'])}  (შეიქმნა {result['created']}, განახლდა {result['updated']})")
    print(f"❌ შეცდომით:  {len(result['failed'])}")
    for name, reason in result["failed"]:
        print(f"   - {name}: {reason}")


if __name__ == "__main__":
    main()
