"""
გაგზავნის შემდეგ შემოწმება: output.json-ის თითოეული ჩანაწერი პორტალიდან ხელახლა იკითხება
და დარდება გაგზავნილს (ჯამები, დამატებითი ველები, ყველა დღე).
გაშვება:  python verify.py      (ან ვებ-ფორმიდან – app.py იძახებს verify_all-ს)
"""
import json
import sys
import time
from pathlib import Path

import requests

OUTPUT_FILE = Path(__file__).resolve().parent / "output.json"
URL = "https://minwage-api.moh.gov.ge/api/TimeSheets/getByContractId"
FIELDS = ["totalDays", "totalHours", "overTime", "night", "holiday", "other", "salary"]


def cell_set(cells):
    return {(c["date"][:10], c["type"], c["value"]) for c in cells or []}


def verify_all(records, headers, log=print):
    """აბრუნებს შეუსაბამობების სიას: [(ჩანაწერი, [პრობლემები])]."""
    bad = []
    for i, o in enumerate(records, start=1):
        params = {"month": o["month"], "year": o["year"], "contractId": o["contractId"]}
        try:
            g = requests.get(URL, headers=headers, params=params, timeout=30).json()
        except (requests.RequestException, ValueError) as e:
            bad.append((o, [f"GET შეცდომა: {e}"]))
            continue

        problems = [f"{k}: პორტალზე {g.get(k)}, გაგზავნილი {o[k]}" for k in FIELDS if str(g.get(k)) != str(o[k])]
        if not g.get("id"):
            problems.append("ტაბელი პორტალზე არ არსებობს")
        if cell_set(g.get("cells")) != cell_set(o["cells"]):
            problems.append("დღეები არ ემთხვევა")
        if problems:
            bad.append((o, problems))
        if i % 10 == 0:
            log(f"   🔎 შემოწმდა {i}/{len(records)}")
        time.sleep(0.3)
    return bad


def main():
    from auth import get_token

    records = json.loads(OUTPUT_FILE.read_text(encoding="utf-8"))
    headers = {"Authorization": f"Bearer {get_token()}", "Accept": "application/json"}
    bad = verify_all(records, headers, log=lambda *_: None)

    print(f"🔎 შემოწმდა {len(records)}, შეუსაბამობა: {len(bad)}")
    for o, problems in bad:
        print(f"   - {o['firstName']} {o['lastName']} ({o['personalId']}): {'; '.join(problems)}")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
