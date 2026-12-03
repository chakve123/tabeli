/*
 * ტაბელის Excel-ის წაკითხვა, შემოწმება და პორტალის თანამშრომლებთან დაკავშირება.
 * Python ვერსიის (test.py) ზუსტი გადატანა – იგივე წესები, იგივე შეცდომის ტექსტები.
 * მუშაობს ბრაუზერშიც (window.TabeliCore) და Node-შიც (ტესტებისთვის).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.TabeliCore = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const SHEET_NAME = "ტაბელი";
  const COL_PERSONAL_ID = 1;   // B – პირადი ნომერი, იწყება #-ით
  const DAY_COL_START = 3;     // D – თვის 1 რიცხვი
  const TOTAL_DAYS_OFFSET = 0; // ბოლო დღის შემდეგ: სულ დღე
  const TOTAL_HOURS_OFFSET = 1; //                   სულ საათი
  const EXTRA_COLS = [         // JSON ველი, წანაცვლება, სათაურის ნაწილი
    ["overTime", 2, "ზეგანაკვე"],
    ["night", 3, "ღამე"],
    ["holiday", 4, "დასვენების"],
    ["other", 5, "სხვა"],
    ["salary", 6, "ანაზღაურება"],
  ];
  const HEADER_SEARCH_ROWS = 20;
  const PERSONAL_ID_LEN = 11;
  const MAX_HOURS_PER_DAY = 24;
  const TYPE_MAP = { "შ": 8, "უ/შ": 3, "ს/ფ": 4, "დ/შ": 9, "დ": 6, "გ": 7 };
  const NUMBER_RE = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/;

  // ---------- დამხმარე ----------

  function excelColName(idx) {
    let name = "";
    idx += 1;
    while (idx) {
      const rem = (idx - 1) % 26;
      idx = Math.floor((idx - 1) / 26);
      name = String.fromCharCode(65 + rem) + name;
    }
    return name;
  }

  function isDate(v) { return v !== null && typeof v === "object" && v.kind === "date"; }
  function isEmpty(v) { return v === null || (typeof v === "string" && v.trim() === ""); }
  function isNumber(v) { return typeof v === "number" && !Number.isNaN(v); }
  function fmt(v) { // Python-ის str()-ის მსგავსი გამოტანა შეცდომის ტექსტებში
    if (v === null) return "None";
    if (isDate(v)) return `${v.y}-${pad2(v.m)}-${pad2(v.d)} 00:00:00`;
    if (typeof v === "boolean") return v ? "True" : "False";
    return String(v);
  }
  function pad2(n) { return String(n).padStart(2, "0"); }
  function daysInMonth(year, month) { return new Date(Date.UTC(year, month, 0)).getUTCDate(); }
  function round2(v) { return Math.round((v + Number.EPSILON) * 100) / 100; }

  // ---------- Excel-ის უჯრების წაკითხვა ----------

  /** ფურცელი → { get(r,c), nRows, nCols }. მნიშვნელობები: null | number | string | boolean | {kind:"date"} */
  function sheetReader(XLSX, ws) {
    const ref = ws["!ref"];
    if (!ref) return { get: () => null, nRows: 0, nCols: 0 };
    const range = XLSX.utils.decode_range(ref);
    const get = (r, c) => {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (!cell || cell.t === "z" || cell.v === undefined || cell.v === null) return null;
      if (cell.t === "n") {
        if (cell.z && XLSX.SSF.is_date(cell.z)) {
          const d = XLSX.SSF.parse_date_code(cell.v);
          return { kind: "date", y: d.y, m: d.m, d: d.d };
        }
        return cell.v;
      }
      if (cell.t === "d") {
        const dt = cell.v;
        return { kind: "date", y: dt.getFullYear(), m: dt.getMonth() + 1, d: dt.getDate() };
      }
      if (cell.t === "b") return cell.v;
      if (cell.t === "e") return cell.w || "#ERROR";
      return String(cell.v);
    };
    return { get, nRows: range.e.r + 1, nCols: range.e.c + 1 };
  }

  // ---------- ველების პარსინგი (test.py-ის იდენტური) ----------

  /** აბრუნებს [personalId, error]. [null,null] – თანამშრომლის სტრიქონი არ არის. */
  function parsePersonalId(raw) {
    if (isEmpty(raw)) return [null, null];
    if (typeof raw === "string" && raw.trim().startsWith("#")) {
      const s = raw.trim().replace(/^#+/, "").trim();
      if (/^\d+$/.test(s) && s.length === PERSONAL_ID_LEN) return [s, null];
      return [null, `არასწორი პირადი ნომერი '${raw}' (#-ის შემდეგ უნდა იყოს ${PERSONAL_ID_LEN} ციფრი)`];
    }
    const digits = isNumber(raw) && Number.isInteger(raw) ? String(raw) : fmt(raw).trim();
    if (/^\d+$/.test(digits) && digits.length >= 9) {
      return [null, `პირადი ნომერი '${fmt(raw)}' #-ის გარეშეა (უნდა იყოს მაგ. #01001012345)`];
    }
    return [null, null];
  }

  /** აბრუნებს [type, value, error]. [null,null,null] – ცარიელი ან 0 საათი. */
  function parseDayCell(raw) {
    if (isEmpty(raw)) return [null, null, null];
    let hours;
    if (typeof raw === "string") {
      const s = raw.trim();
      if (Object.prototype.hasOwnProperty.call(TYPE_MAP, s)) return [TYPE_MAP[s], null, null];
      const t = s.replace(",", ".");
      if (!NUMBER_RE.test(t)) {
        return [null, null, `უცნობი მნიშვნელობა '${s}' (დაშვებულია: საათების რიცხვი ან ${Object.keys(TYPE_MAP).join(", ")})`];
      }
      hours = parseFloat(t);
    } else if (isNumber(raw)) {
      hours = raw;
    } else {
      const typeName = isDate(raw) ? "datetime" : typeof raw === "boolean" ? "bool" : typeof raw;
      return [null, null, `უცნობი ტიპის მნიშვნელობა '${fmt(raw)}' (${typeName})`];
    }
    if (!Number.isInteger(hours)) return [null, null, `საათი მთელი რიცხვი არ არის: ${hours}`];
    if (hours < 0 || hours > MAX_HOURS_PER_DAY) {
      return [null, null, `საათების რაოდენობა არასწორია: ${hours} (უნდა იყოს 0–${MAX_HOURS_PER_DAY})`];
    }
    if (hours === 0) return [null, null, null];
    return [0, hours, null];
  }

  /** რიცხვითი ველი. აბრუნებს [value, error]. */
  function parseNumber(raw) {
    if (isEmpty(raw)) return [null, null];
    let v = raw;
    if (typeof raw === "string") {
      const t = raw.trim().replace(",", ".");
      if (!NUMBER_RE.test(t)) return [null, `რიცხვი არ არის: '${raw}'`];
      v = parseFloat(t);
    }
    if (!isNumber(v)) return [null, `რიცხვი არ არის: '${fmt(raw)}'`];
    if (v < 0) return [null, `უარყოფითი მნიშვნელობა: ${v}`];
    return [Number.isInteger(v) ? v : round2(v), null];
  }

  // ---------- ფორმატი ----------

  function getLayout(year, month) {
    const n = daysInMonth(year, month);
    const after = DAY_COL_START + n;
    const dayCols = [];
    for (let c = DAY_COL_START; c < after; c++) dayCols.push(c);
    return {
      daysInMonth: n,
      dayCols,
      totalDays: after + TOTAL_DAYS_OFFSET,
      totalHours: after + TOTAL_HOURS_OFFSET,
      extras: EXTRA_COLS.map(([field, off, label]) => ({ field, col: after + off, label })),
    };
  }

  function checkLayout(sh, year, month, layout) {
    const errors = [];
    const top = Math.min(HEADER_SEARCH_ROWS, sh.nRows);
    const n = layout.daysInMonth;

    const lastCol = Math.max(layout.totalHours, ...layout.extras.map((e) => e.col));
    if (sh.nCols <= lastCol) {
      return [`ფაილში მხოლოდ ${sh.nCols} სვეტია, ${pad2(month)} თვისთვის საჭიროა მინიმუმ ` +
              `${lastCol + 1} (სვეტამდე ${excelColName(lastCol)}) – ფორმატი არ ემთხვევა`];
    }

    let foundDays = false;
    for (let r = 0; r < top && !foundDays; r++) {
      foundDays = layout.dayCols.every((c, i) => {
        const v = sh.get(r, c);
        return isNumber(v) && Math.trunc(v) === i + 1;
      });
    }
    if (!foundDays) {
      errors.push(`სათაურში ვერ ვიპოვე დღეების ნუმერაცია 1–${n} სვეტებში ` +
                  `${excelColName(layout.dayCols[0])}–${excelColName(layout.dayCols[n - 1])}`);
    }

    const expected = [[layout.totalDays, "დღე"], [layout.totalHours, "საათი"],
                      ...layout.extras.map((e) => [e.col, e.label])];
    for (const [col, label] of expected) {
      let ok = false;
      for (let r = 0; r < top && !ok; r++) {
        const v = sh.get(r, col);
        ok = typeof v === "string" && v.includes(label);
      }
      if (!ok) errors.push(`სვეტ ${excelColName(col)}-ის სათაურში ვერ ვიპოვე '${label}' – ფორმატი შეიცვალა?`);
    }

    for (let r = 0; r < top; r++) {
      const a = sh.get(r, 0);
      if (typeof a === "string" && a.includes("საანგარიშო პერიოდი")) {
        for (let c = 1; c < sh.nCols; c++) {
          const d = sh.get(r, c);
          if (isDate(d) && (d.y !== year || d.m !== month)) {
            errors.push(`საანგარიშო პერიოდი (${d.y}-${pad2(d.m)}-${pad2(d.d)}) არ ემთხვევა ფაილის სახელს (${year}-${pad2(month)})`);
          }
        }
        break;
      }
    }
    return errors;
  }

  // ---------- Excel-ის წაკითხვა ----------

  /** აბრუნებს { rows, errors }. data – ArrayBuffer / Uint8Array / Buffer. */
  function readExcel(XLSX, data, year, month) {
    let wb;
    try {
      wb = XLSX.read(data, { type: "array", cellNF: true, cellDates: false, cellFormula: false, cellHTML: false });
    } catch (e) {
      return { rows: [], errors: [`Excel ფაილი ვერ წავიკითხე: ${e.message}`] };
    }
    const ws = wb.Sheets[SHEET_NAME];
    if (!ws) return { rows: [], errors: [`Excel-ში ვერ ვიპოვე ფურცელი '${SHEET_NAME}'`] };

    const sh = sheetReader(XLSX, ws);
    const layout = getLayout(year, month);
    const errors = checkLayout(sh, year, month, layout);
    if (errors.length) return { rows: [], errors };

    const rows = [];
    const seen = {};
    for (let r = 0; r < sh.nRows; r++) {
      const excelRow = r + 1;
      const [pid, pidError] = parsePersonalId(sh.get(r, COL_PERSONAL_ID));
      if (pidError) { errors.push(`სტრიქონი ${excelRow}, სვეტი ${excelColName(COL_PERSONAL_ID)}: ${pidError}`); continue; }
      if (pid === null) continue;

      const where = `სტრიქონი ${excelRow} (პირადი ${pid})`;
      if (seen[pid]) { errors.push(`${where}: პირადი ნომერი მეორდება (პირველად – სტრიქონი ${seen[pid]})`); continue; }
      seen[pid] = excelRow;

      const cells = [];
      let totalHours = 0, totalDays = 0;
      layout.dayCols.forEach((col, i) => {
        const day = i + 1;
        const [type, value, err] = parseDayCell(sh.get(r, col));
        if (err) { errors.push(`${where}, უჯრა ${excelColName(col)}${excelRow} (${day} რიცხვი): ${err}`); return; }
        if (type === null) return;
        cells.push({ type, value, date: `${year}-${pad2(month)}-${pad2(day)}T00:00:00` });
        if (type === 0) { totalHours += value; totalDays += 1; }
      });

      for (const [col, label, calc] of [[layout.totalDays, "დღე", totalDays], [layout.totalHours, "საათი", totalHours]]) {
        const [val, numErr] = parseNumber(sh.get(r, col));
        const ref = `${excelColName(col)}${excelRow}`;
        if (numErr) errors.push(`${where}, უჯრა ${ref} (სულ ${label}): ${numErr}`);
        else if (val !== calc) errors.push(`${where}, უჯრა ${ref}: Excel-ში სულ ${label} = ${fmt(val)}, დღეებიდან დაითვალა ${calc}`);
      }

      const extras = {};
      for (const { field, col, label } of layout.extras) {
        const [val, numErr] = parseNumber(sh.get(r, col));
        if (numErr) errors.push(`${where}, უჯრა ${excelColName(col)}${excelRow} (${label}): ${numErr}`);
        extras[field] = val;
      }

      rows.push({ excel_row: excelRow, personal_id: pid, cells, total_days: totalDays, total_hours: totalHours, extras });
    }
    return { rows, errors };
  }

  // ---------- პორტალის თანამშრომლებთან დაკავშირება ----------

  function buildRecord(emp, row, year, month) {
    return {
      contractId: emp.contractId,
      personalId: emp.personalId,
      firstName: emp.firstName,
      lastName: emp.lastName,
      positionName: emp.positionName,
      year: String(year),
      month: String(month),
      cells: row.cells,
      totalDays: row.total_days,
      totalHours: row.total_hours,
      overTime: row.extras.overTime,
      night: row.extras.night,
      holiday: row.extras.holiday,
      other: row.extras.other,
      salary: row.extras.salary,
    };
  }

  /** აბრუნებს { records, notFound, empty, errors }. ერთ პირად ნომერზე რამდენიმე კონტრაქტი – შეცდომა. */
  function matchRows(rows, employees, year, month) {
    const byPid = {};
    for (const e of employees) {
      const lst = (byPid[e.personalId] = byPid[e.personalId] || []);
      if (lst.every((x) => x.contractId !== e.contractId)) lst.push(e);
    }
    const records = [], notFound = [], empty = [], errors = [];
    for (const row of rows) {
      const cands = byPid[row.personal_id] || [];
      if (!cands.length) notFound.push(row);
      else if (cands.length > 1) {
        const listed = cands.map((e) => `${e.positionName} (contractId ${e.contractId})`).join("; ");
        errors.push(`სტრიქონი ${row.excel_row} (პირადი ${row.personal_id}): პორტალზე ${cands.length} ` +
                    `კონტრაქტია – ${listed}. დატოვე პორტალზე მხოლოდ სწორი და გაუშვი თავიდან.`);
      } else if (!row.cells.length) empty.push(row);
      else records.push(buildRecord(cands[0], row, year, month));
    }
    return { records, notFound, empty, errors };
  }

  // ---------- გაგზავნილის შედარება პორტალთან (verify.py) ----------

  const VERIFY_FIELDS = ["totalDays", "totalHours", "overTime", "night", "holiday", "other", "salary"];
  const DATA_FIELDS = ["cells", ...VERIFY_FIELDS];

  function normVal(v) {
    if (v === undefined || v === null || v === "") return null;
    const n = Number(v);
    return Number.isNaN(n) ? String(v) : n;
  }
  function cellKey(c) { return `${String(c.date).slice(0, 10)}|${c.type}|${normVal(c.value)}`; }

  /** პორტალის ჩანაწერი vs გაგზავნილი → პრობლემების სია (ცარიელი = ემთხვევა). */
  function compareRecord(portal, sent) {
    const problems = [];
    for (const k of VERIFY_FIELDS) {
      if (normVal(portal[k]) !== normVal(sent[k])) {
        problems.push(`${k}: პორტალზე ${fmt(normVal(portal[k]))}, გაგზავნილი ${fmt(normVal(sent[k]))}`);
      }
    }
    if (!portal.id) problems.push("ტაბელი პორტალზე არ არსებობს");
    const a = new Set((portal.cells || []).map(cellKey));
    const b = new Set((sent.cells || []).map(cellKey));
    if (a.size !== b.size || [...a].some((k) => !b.has(k))) problems.push("დღეები არ ემთხვევა");
    return problems;
  }

  return {
    SHEET_NAME, TYPE_MAP, DATA_FIELDS, VERIFY_FIELDS,
    excelColName, parsePersonalId, parseDayCell, parseNumber, getLayout,
    readExcel, matchRows, buildRecord, compareRecord, daysInMonth,
  };
});
