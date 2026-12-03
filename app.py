"""
ტაბელის ატვირთვა მინიმალური ხელფასის პორტალზე – ვებ-ფორმა.

გაშვება:  start.bat  (ან  python app.py)
ბრაუზერში თავისით გაიხსნება http://127.0.0.1:8765
სერვერი მხოლოდ ამ კომპიუტერიდან არის ხელმისაწვდომი. პაროლი არსად ინახება.
"""
import base64
import json
import re
import threading
import time
import traceback
import uuid
import webbrowser
from datetime import date
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs

from auth import login
from test import read_excel, fetch_all_employees, match_rows, OUTPUT_FILE
from callmethod import send_all
from verify import verify_all

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
LOG_DIR = BASE_DIR / "logs"
HOST, PORT = "127.0.0.1", 8765
MAX_UPLOAD_BYTES = 20 * 1024 * 1024

MONTHS = ["იანვარი", "თებერვალი", "მარტი", "აპრილი", "მაისი", "ივნისი",
          "ივლისი", "აგვისტო", "სექტემბერი", "ოქტომბერი", "ნოემბერი", "დეკემბერი"]

JOBS = {}
RUN_LOCK = threading.Lock()  # ერთდროულად მხოლოდ ერთი ატვირთვა


class Job:
    def __init__(self, year, month, dry_run):
        self.id = uuid.uuid4().hex
        self.lines = []
        self.done = False
        self.result = None  # {"status": ok|warn|error, "title": ..., "items": [...]}
        stamp = time.strftime("%Y%m%d-%H%M%S")
        self.tag = f"{year}-{month:02d}_{stamp}{'_შემოწმება' if dry_run else ''}"
        LOG_DIR.mkdir(exist_ok=True)
        self.log_file = LOG_DIR / f"{self.tag}.txt"

    def log(self, *parts):
        line = " ".join(str(p) for p in parts)
        self.lines.append(line)
        with open(self.log_file, "a", encoding="utf-8") as f:
            f.write(line + "\n")

    def finish(self, status, title, items=()):
        self.result = {"status": status, "title": title, "items": list(items),
                       "log_file": str(self.log_file.relative_to(BASE_DIR))}
        self.log("")
        self.log("=" * 50)
        self.log(title)
        for it in items:
            self.log("   - " + it)
        self.done = True


def run_job(job, p):
    year, month, dry_run = p["year"], p["month"], p["dry_run"]
    period = f"{MONTHS[month - 1]} {year}"
    log = job.log
    try:
        log(f"📅 პერიოდი: {period}{'  (მხოლოდ შემოწმება – პორტალზე არაფერი შეიცვლება)' if dry_run else ''}")

        # 0) ფაილის სახელში თუ თარიღია, უნდა ემთხვეოდეს არჩეულს
        m = re.search(r"(\d{4})-(\d{2})\.xlsx$", p["filename"], flags=re.IGNORECASE)
        if m and (int(m.group(1)), int(m.group(2))) != (year, month):
            return job.finish("error", "❌ ფაილი სხვა თვისაა", [
                f"ფაილის სახელში წერია {m.group(1)}-{m.group(2)}, არჩეულია {year}-{month:02d}. "
                "შეამოწმე წელი/თვე ან ფაილი."])

        UPLOAD_DIR.mkdir(exist_ok=True)
        excel_path = UPLOAD_DIR / f"{job.tag}.xlsx"
        excel_path.write_bytes(p["file"])
        log(f"📂 ფაილი: {p['filename']}  (შენახულია: uploads/{excel_path.name})")

        # 1) Excel-ის შემოწმება – შეცდომისას პორტალს საერთოდ არ მივმართავთ
        log("🔍 Excel-ის შემოწმება...")
        rows, errors = read_excel(excel_path, year, month)
        if errors:
            return job.finish("error", f"❌ Excel-ში ნაპოვნია {len(errors)} შეცდომა – პორტალზე არაფერი გაიგზავნა. "
                                       "გაასწორე ფაილი და ატვირთე თავიდან.", errors)
        log(f"✅ Excel სწორია: {len(rows)} თანამშრომელი, ჯამები ემთხვევა")

        if p["only"]:
            missing = p["only"] - {r["personal_id"] for r in rows}
            if missing:
                return job.finish("error", "❌ მითითებული პირადი ნომერი Excel-ში ვერ მოიძებნა", sorted(missing))
            rows = [r for r in rows if r["personal_id"] in p["only"]]
            log(f"🎯 მხოლოდ {len(rows)} თანამშრომელი: {', '.join(sorted(p['only']))}")

        # 2) ავტორიზაცია
        log("🔐 პორტალზე შესვლა...")
        token = login(p["user"], p["password"])
        headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
        log("✅ ავტორიზაცია წარმატებულია")

        # 3) პორტალის თანამშრომლები და დაკავშირება
        employees = fetch_all_employees(headers, year, month, log=log)
        log(f"👥 პორტალზე {len(employees)} თანამშრომელია ({period})")
        records, not_found, empty, match_errors = match_rows(rows, employees, year, month)
        if match_errors:
            return job.finish("error", f"❌ ერთ პირად ნომერზე რამდენიმე კონტრაქტი ({len(match_errors)}) – "
                                       "პორტალზე არაფერი გაიგზავნა.", match_errors)

        OUTPUT_FILE.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
        (LOG_DIR / f"{job.tag}_records.json").write_text(
            json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")

        problems = [f"პორტალზე ვერ მოიძებნა – Excel-ის სტრიქონი {r['excel_row']}, პირადი {r['personal_id']}"
                    for r in not_found]
        notes = [f"ცარიელი სტრიქონი (დღეები არ აქვს), გამოტოვდა – სტრიქონი {r['excel_row']}, პირადი {r['personal_id']}"
                 for r in empty]
        log(f"🔗 გასაგზავნად მზადაა: {len(records)}, პორტალზე ვერ მოიძებნა: {len(not_found)}, ცარიელი: {len(empty)}")

        if dry_run:
            status = "warn" if problems else "ok"
            return job.finish(status, f"🔍 შემოწმება დასრულდა: {len(records)} თანამშრომელი მზადაა გასაგზავნად "
                                      "(პორტალზე არაფერი შეცვლილა)", problems + notes)

        # 4) გაგზავნა
        log("")
        log(f"📤 გაგზავნა ({len(records)} თანამშრომელი)...")
        res = send_all(records, headers, log=log)
        problems += [f"{name}: {reason}" for name, reason in res["failed"]]

        # 5) შემოწმება – პორტალიდან ხელახლა წაკითხვა
        sent = [r for r in records if r["personalId"] in res["succeeded_ids"]]
        log("")
        log(f"🔎 შემოწმება: პორტალიდან ხელახლა ვკითხულობ {len(sent)} ტაბელს...")
        bad = verify_all(sent, headers, log=log)
        problems += [f"{o['firstName']} {o['lastName']} ({o['personalId']}) – პორტალზე არ ემთხვევა: {'; '.join(pr)}"
                     for o, pr in bad]

        ok_count = len(sent) - len(bad)
        title = (f"{'✅' if not problems else '⚠'} {period}: შევიდა და შემოწმდა {ok_count} / {len(rows)} "
                 f"(შეიქმნა {res['created']}, განახლდა {res['updated']})")
        if problems:
            title += f" – ყურადსაღებია {len(problems)}"
        job.finish("warn" if problems else "ok", title, problems + notes)

    except Exception as e:
        log(traceback.format_exc())
        job.finish("error", f"❌ შეცდომა: {e}")
    finally:
        RUN_LOCK.release()


# ===================== HTTP =====================

class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):  # კონსოლში ყოველი მოთხოვნა არ გამოვიტანოთ
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _json(self, code, obj):
        self._send(code, json.dumps(obj, ensure_ascii=False))

    def do_GET(self):
        url = urlparse(self.path)
        if url.path == "/":
            return self._send(200, PAGE, "text/html; charset=utf-8")
        if url.path == "/status":
            q = parse_qs(url.query)
            job = JOBS.get(q.get("job", [""])[0])
            if not job:
                return self._json(404, {"error": "job ვერ მოიძებნა"})
            start = int(q.get("from", ["0"])[0])
            return self._json(200, {"lines": job.lines[start:], "next": len(job.lines),
                                    "done": job.done, "result": job.result})
        self._send(404, "not found", "text/plain")

    def do_POST(self):
        if urlparse(self.path).path != "/run":
            return self._send(404, "not found", "text/plain")
        length = int(self.headers.get("Content-Length") or 0)
        if length > MAX_UPLOAD_BYTES * 2:
            return self._json(413, {"error": "ფაილი ძალიან დიდია"})
        try:
            body = json.loads(self.rfile.read(length))
            p = {
                "user": str(body["user"]).strip(),
                "password": str(body["password"]),
                "year": int(body["year"]),
                "month": int(body["month"]),
                "dry_run": bool(body.get("dry_run")),
                "filename": str(body["filename"]),
                "file": base64.b64decode(body["file"]),
                "only": {s.lstrip("#") for s in re.split(r"[\s,;]+", str(body.get("only") or "")) if s.strip()},
            }
        except (ValueError, KeyError, TypeError):
            return self._json(400, {"error": "არასწორი მოთხოვნა"})

        if not p["user"] or not p["password"]:
            return self._json(400, {"error": "შეიყვანე მომხმარებელი და პაროლი"})
        if not (2020 <= p["year"] <= 2100 and 1 <= p["month"] <= 12):
            return self._json(400, {"error": "არასწორი წელი/თვე"})
        if not p["filename"].lower().endswith(".xlsx") or not p["file"]:
            return self._json(400, {"error": "აირჩიე Excel ფაილი (.xlsx)"})
        if any(not (s.isdigit() and len(s) == 11) for s in p["only"]):
            return self._json(400, {"error": "პირადი ნომერი უნდა იყოს 11 ციფრი"})
        if not RUN_LOCK.acquire(blocking=False):
            return self._json(409, {"error": "სხვა ატვირთვა ჯერ მიმდინარეობს – დაელოდე დასრულებას"})

        job = Job(p["year"], p["month"], p["dry_run"])
        JOBS[job.id] = job
        threading.Thread(target=run_job, args=(job, p), daemon=True).start()
        self._json(200, {"job": job.id})


def default_period():
    """ნაგულისხმევად – წინა თვე (ჩვეულებრივ ტაბელი გასული თვისაა)."""
    t = date.today()
    return (t.year, t.month - 1) if t.month > 1 else (t.year - 1, 12)


def build_page():
    y, m = default_period()
    years = "".join(f'<option value="{v}"{" selected" if v == y else ""}>{v}</option>'
                    for v in range(date.today().year - 2, date.today().year + 2))
    months = "".join(f'<option value="{i}"{" selected" if i == m else ""}>{i:02d} – {name}</option>'
                     for i, name in enumerate(MONTHS, start=1))
    return PAGE_TEMPLATE.replace("{{YEARS}}", years).replace("{{MONTHS}}", months)


PAGE_TEMPLATE = """<!DOCTYPE html>
<html lang="ka">
<head>
<meta charset="utf-8">
<title>ტაბელის ატვირთვა</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
  :root { --bg:#f4f6f9; --card:#fff; --text:#1f2933; --muted:#6b7785; --line:#dde3ea;
          --accent:#1f6feb; --ok:#1a7f37; --warn:#9a6700; --err:#cf222e; }
  * { box-sizing: border-box; }
  body { margin:0; font-family: "Segoe UI", "Sylfaen", sans-serif; background:var(--bg); color:var(--text); }
  main { max-width: 860px; margin: 32px auto; padding: 0 16px; }
  h1 { font-size: 22px; margin: 0 0 4px; }
  .sub { color: var(--muted); margin: 0 0 20px; font-size: 14px; }
  .card { background:var(--card); border:1px solid var(--line); border-radius:10px; padding:20px; margin-bottom:16px; }
  .grid { display:grid; grid-template-columns: 1fr 1fr; gap: 14px 16px; }
  @media (max-width: 600px) {
    main { margin: 12px auto; padding: 0 10px; }
    .grid { grid-template-columns: 1fr; }
    .card { padding: 14px; }
    h1 { font-size: 19px; }
    button { width: 100%; padding: 13px; }
    #log { height: 260px; font-size: 11.5px; }
  }
  label { display:block; font-size:13px; color:var(--muted); margin-bottom:5px; }
  input[type=text], input[type=password], select, input[type=file] {
    width:100%; padding:9px 10px; border:1px solid var(--line); border-radius:7px; font:inherit; background:#fff; }
  .full { grid-column: 1 / -1; }
  .check { display:flex; align-items:center; gap:8px; font-size:14px; color:var(--text); margin:0; }
  .actions { display:flex; gap:10px; margin-top:18px; }
  button { padding:10px 18px; border-radius:7px; border:1px solid var(--accent); font:inherit; cursor:pointer;
           background:var(--accent); color:#fff; }
  button.secondary { background:#fff; color:var(--accent); }
  button:disabled { opacity:.5; cursor:default; }
  #result { display:none; }
  #result h2 { font-size:17px; margin:0 0 10px; }
  #result.ok { border-left:5px solid var(--ok); } #result.warn { border-left:5px solid var(--warn); }
  #result.error { border-left:5px solid var(--err); }
  #result ul { margin:0; padding-left:20px; font-size:14px; } #result li { margin:3px 0; }
  .muted { color:var(--muted); font-size:13px; }
  #log { background:#0d1117; color:#d1d9e0; font-family: Consolas, monospace; font-size:12.5px; border-radius:8px;
         padding:12px; height:340px; overflow:auto; white-space:pre-wrap; margin:0; }
  .spin { display:inline-block; width:12px; height:12px; border:2px solid var(--line); border-top-color:var(--accent);
          border-radius:50%; animation:s 1s linear infinite; vertical-align:-1px; margin-right:6px; }
  @keyframes s { to { transform: rotate(360deg); } }
</style>
</head>
<body>
<main>
  <h1>ტაბელის ატვირთვა – მინიმალური ხელფასის პორტალი</h1>
  <p class="sub">შეავსე ველები, აირჩიე თვე და Excel ფაილი. პაროლი არსად ინახება.</p>

  <form id="f" class="card">
    <div class="grid">
      <div><label for="user">მომხმარებელი (პირადი ნომერი)</label><input type="text" id="user" autocomplete="username" required></div>
      <div><label for="password">პაროლი</label><input type="password" id="password" autocomplete="current-password" required></div>
      <div><label for="year">წელი</label><select id="year">{{YEARS}}</select></div>
      <div><label for="month">თვე</label><select id="month">{{MONTHS}}</select></div>
      <div class="full"><label for="file">Excel ფაილი (ტაბელი, .xlsx)</label><input type="file" id="file" accept=".xlsx" required></div>
      <div class="full"><label for="only">მხოლოდ ეს პირადი ნომრები (არასავალდებულო; ცარიელი = ყველა Excel-იდან)</label>
        <input type="text" id="only" placeholder="მაგ. 59001096647, 01024034058"></div>
      <div class="full"><label class="check"><input type="checkbox" id="dry">
        მხოლოდ შემოწმება – Excel-ს და პორტალთან შესაბამისობას ამოწმებს, პორტალზე არაფერს ცვლის</label></div>
    </div>
    <div class="actions"><button type="submit" id="go">ატვირთვა</button></div>
  </form>

  <section id="result" class="card"><h2 id="rtitle"></h2><ul id="ritems"></ul><p class="muted" id="rfile"></p></section>

  <section class="card">
    <div class="muted" id="state" style="margin-bottom:8px">მზადაა</div>
    <pre id="log"></pre>
  </section>
</main>
<script>
const $ = id => document.getElementById(id);
const MONTHS = """ + json.dumps(MONTHS, ensure_ascii=False) + """;

function readFile(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result.split(",")[1]);
    r.onerror = () => rej(r.error);
    r.readAsDataURL(file);
  });
}

function setBusy(b, text) {
  $("go").disabled = b;
  $("state").innerHTML = b ? '<span class="spin"></span>' : "";
  $("state").append(text);
}

function showResult(r) {
  const box = $("result");
  box.className = "card " + r.status;
  box.style.display = "block";
  $("rtitle").textContent = r.title;
  $("ritems").replaceChildren(...r.items.map(t => { const li = document.createElement("li"); li.textContent = t; return li; }));
  $("rfile").textContent = "სრული ჟურნალი: " + r.log_file;
}

$("f").addEventListener("submit", async ev => {
  ev.preventDefault();
  const file = $("file").files[0];
  const year = +$("year").value, month = +$("month").value, dry = $("dry").checked;
  if (!file) return;
  const period = MONTHS[month - 1] + " " + year;
  const only = $("only").value.trim();
  if (!dry && !confirm("ტაბელი აიტვირთება პორტალზე: " + period + "\\nფაილი: " + file.name +
      (only ? "\\nმხოლოდ: " + only : "\\nყველა თანამშრომელი") + "\\n\\nგავაგრძელო?")) return;

  $("result").style.display = "none";
  $("log").textContent = "";
  setBusy(true, dry ? "მიმდინარეობს შემოწმება..." : "მიმდინარეობს ატვირთვა... (ფანჯარა არ დახურო)");

  let resp;
  try {
    resp = await fetch("/run", { method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ user: $("user").value, password: $("password").value, year, month,
                             dry_run: dry, only: $("only").value, filename: file.name, file: await readFile(file) }) });
  } catch (e) { setBusy(false, "❌ სერვერთან კავშირი ვერ დამყარდა – გაშვებულია start.bat?"); return; }
  const data = await resp.json();
  if (!resp.ok) { setBusy(false, "❌ " + data.error); return; }

  let next = 0;
  const poll = async () => {
    const s = await (await fetch("/status?job=" + data.job + "&from=" + next)).json();
    if (s.lines.length) {
      const log = $("log");
      log.textContent += s.lines.join("\\n") + "\\n";
      log.scrollTop = log.scrollHeight;
    }
    next = s.next;
    if (s.done) { setBusy(false, "დასრულდა"); showResult(s.result); }
    else setTimeout(poll, 700);
  };
  poll();
});
</script>
</body>
</html>
"""

PAGE = build_page()


def tailscale_ip():
    """Tailscale-ის IPv4 მისამართი (100.x.y.z) ან None, თუ Tailscale არ არის გაშვებული."""
    import shutil
    import subprocess
    exe = shutil.which("tailscale") or r"C:\Program Files\Tailscale\tailscale.exe"
    try:
        out = subprocess.run([exe, "ip", "-4"], capture_output=True, text=True, timeout=10).stdout.strip()
    except (OSError, subprocess.SubprocessError):
        return None
    return out.splitlines()[0].strip() if out else None


def main():
    import sys
    remote = "--remote" in sys.argv

    try:
        server = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError:
        raise SystemExit(f"❌ პორტი {PORT} დაკავებულია – პროგრამა უკვე გაშვებულია? დახურე ძველი ფანჯარა.")
    servers = [server]
    url = f"http://{HOST}:{PORT}"
    print(f"✅ პროგრამა გაშვებულია: {url}")

    if remote:
        # მხოლოდ Tailscale-ის ქსელზე ვხსნით (ოფისის ქსელზე და ინტერნეტში – არა)
        ts_ip = tailscale_ip()
        if not ts_ip:
            print("⚠ Tailscale ვერ ვიპოვე ან არ არის ჩართული – სხვა მოწყობილობიდან წვდომა არ იქნება.")
        else:
            try:
                servers.append(ThreadingHTTPServer((ts_ip, PORT), Handler))
                print(f"📱 ტელეფონიდან / სხვა კომპიუტერიდან (Tailscale): http://{ts_ip}:{PORT}")
            except OSError as e:
                print(f"⚠ Tailscale მისამართზე გახსნა ვერ მოხერხდა: {e}")

    print("   დასახურად – დახურე ეს ფანჯარა (ან Ctrl+C).")
    for s in servers[1:]:
        threading.Thread(target=s.serve_forever, daemon=True).start()
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
