// 엑셀 워크시트 ↔ 화면 표 변환. 브라우저(window.RosterSheet)와 node 테스트(require)가 같이 쓴다.
// ExcelJS 워크북·워크시트 객체를 받고, ExcelJS 자체는 불러오지 않는다.
(function (root) {
  "use strict";

  const pad = n => String(n).padStart(2, "0");

  /** 셀 값을 화면에 보일 글자로 바꾼다. */
  function cellText(value) {
    if (value == null) return "";
    if (value instanceof Date) {
      return `${value.getUTCFullYear()}-${pad(value.getUTCMonth() + 1)}-${pad(value.getUTCDate())}`;
    }
    if (typeof value === "object") {
      if (value.richText) return value.richText.map(t => t.text).join("");
      if ("result" in value || value.formula || value.sharedFormula) return cellText(value.result);
      if ("text" in value) return cellText(value.text);
      if (value.error) return String(value.error);
      return "";
    }
    if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
    return String(value);
  }

  // 열 이름으로 정하는 칸 종류 — 화면 글자와 엑셀 값 사이를 이 종류대로 바꾼다
  const KINDS = [
    { kind: "date", test: h => /생일|생년월일/.test(h) },
    { kind: "mark", test: h => /행삶|양육/.test(h) },   // 출석 화면과 같이 1 = ◯, 0 = △
    { kind: "pick", test: h => /직분|목장|셀|상태/.test(h) },  // 그 칸에 이미 쓰인 값 중에서 고른다
  ];
  const columnKind = header => (KINDS.find(k => k.test(header)) || {}).kind || null;

  /** 고르기 창에 보일 값. 고르기 칸이 아니면 null. used = 그 칸에 이미 쓰인 값 */
  function choices(kind, used) {
    if (kind === "mark") return ["◯", "△"];
    if (kind === "pick") return used;
    return null;
  }

  const DAY = 86400000, EXCEL_EPOCH = Date.UTC(1899, 11, 30);
  const ymd = d => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  const isSerial = n => Number.isInteger(n) && n > 0 && n < 100000;           // 엑셀 날짜 일련번호
  const isYmdNumber = n => Number.isInteger(n) && n >= 19000101 && n <= 21001231; // 19961013 꼴

  /** 셀 값을 칸 종류에 맞는 화면 글자로 바꾼다. */
  function displayText(value, kind) {
    if (value && typeof value === "object" && "result" in value) value = value.result;
    if (kind === "date" && typeof value === "number") {
      if (isSerial(value)) return ymd(new Date(EXCEL_EPOCH + value * DAY));
      if (isYmdNumber(value)) return String(value).replace(/(\d{4})(\d\d)(\d\d)/, "$1-$2-$3");
    }
    if (kind === "mark") {
      const t = cellText(value).trim();
      if (t === "1") return "◯";
      if (t === "0") return "△";
    }
    return cellText(value);
  }

  /** 화면 글자를 원래 셀 형식에 맞는 엑셀 값으로 되돌린다. */
  function toValue(text, original, kind) {
    if (text === "") return null;
    if (original && typeof original === "object" && "result" in original) original = original.result;
    if (kind === "date") {
      const m = text.trim().match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})$/);
      if (m) {
        const t = Date.UTC(+m[1], +m[2] - 1, +m[3]);
        if (original instanceof Date) return new Date(t);
        if (typeof original === "number" && isYmdNumber(original)) return +m[1] * 10000 + +m[2] * 100 + +m[3];
        if (typeof original === "number") return Math.round((t - EXCEL_EPOCH) / DAY);
      }
    }
    if (kind === "mark") {
      const t = text.trim();
      const n = /^(◯|○|O|o|1|완료)$/.test(t) ? 1 : /^(△|0|진행중)$/.test(t) ? 0 : null;
      if (n != null) return typeof original === "string" ? String(n) : n;
    }
    if (typeof original === "number" && /^-?\d+(\.\d+)?$/.test(text)) return Number(text);
    return text;
  }

  /** 주보·대표기도 설정을 담는 시트 — 명단 시트 후보가 아니다 (church.js 가 이 이름으로 읽고 쓴다) */
  const SETTING_SHEETS = ["주보설정", "대표기도설정"];

  /** 「26년명단」처럼 이름이 「명단」으로 끝나는 시트 목록과, 올해 시트(없으면 첫 시트)를 돌려준다. */
  function rosterSheets(workbook, year) {
    const all = workbook.worksheets.map(ws => ws.name);
    const names = all.filter(n => n.trim().endsWith("명단"));
    const others = all.filter(n => !SETTING_SHEETS.includes(n));   // 「명단」 시트가 없어도 설정 시트는 명단 후보가 아니다
    const list = names.length ? names : others.length ? others : all;
    const yy = year % 100;
    const wanted = [`${yy}년명단`, `${pad(yy)}년명단`, `${year}년명단`];
    return { names: list, defaultName: wanted.find(n => list.includes(n)) || list[0] };
  }

  /** 1행을 머리로, 그 아래를 데이터로 읽는다. 끝에 이어진 빈 행은 버린다. */
  function readTable(ws) {
    const headRow = ws.getRow(1);
    const headers = [];
    for (let c = 1; c <= headRow.cellCount; c++) headers.push(cellText(headRow.getCell(c).value).trim());
    while (headers.length && !headers[headers.length - 1]) headers.pop();
    const kinds = headers.map(columnKind);

    const rows = [];
    for (let r = 2; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      rows.push({ src: r, vals: headers.map((_, i) => displayText(row.getCell(i + 1).value, kinds[i])) });
    }
    while (rows.length && rows[rows.length - 1].vals.every(v => !v.trim())) rows.pop();
    return { headers, rows };
  }

  /**
   * 화면 표를 워크시트에 쓴다. rows[i].src 는 원래 엑셀 행 번호(새 행이면 null).
   * 머리 밖 열과 셀 서식은 원래 행에서 그대로 옮기고, 글자가 바뀐 칸만 새 값으로 쓴다.
   */
  function writeTable(ws, table) {
    const { headers, rows } = table;
    const oldEnd = readTable(ws).rows.length + 1;
    const colCount = Math.max(headers.length, ws.columnCount);
    const kinds = headers.map(columnKind);

    const snap = new Map();
    for (let r = 2; r <= oldEnd; r++) {
      const row = ws.getRow(r);
      const cells = [];
      for (let c = 1; c <= colCount; c++) {
        const cell = row.getCell(c);
        cells.push({ value: cell.value, style: cell.style });
      }
      snap.set(r, { cells, height: row.height });
    }
    const styleRow = snap.get(2);

    rows.forEach((item, i) => {
      const r = i + 2;
      const src = item.src != null ? snap.get(item.src) : null;
      const moved = !src || item.src !== r;
      const target = ws.getRow(r);
      if (src && moved) target.height = src.height;
      for (let c = 1; c <= colCount; c++) {
        const cell = target.getCell(c);
        const orig = src ? src.cells[c - 1] : null;
        if (moved) {
          let v = orig ? orig.value : null;
          // ponytail: 자리를 옮긴 행의 수식은 결과 값으로 굳힌다. 명단에 행 참조 수식이 생기면 다시 본다.
          if (v && typeof v === "object" && (v.formula || v.sharedFormula)) v = v.result ?? null;
          cell.value = v;
          const style = orig ? orig.style : styleRow && styleRow.cells[c - 1].style;
          if (style) cell.style = style;
        }
        if (c <= headers.length) {
          const text = item.vals[c - 1] ?? "";
          const kind = kinds[c - 1];
          if (text !== displayText(orig ? orig.value : null, kind)) cell.value = toValue(text, orig && orig.value, kind);
        }
      }
    });

    const newEnd = rows.length + 1;
    if (oldEnd > newEnd) ws.spliceRows(newEnd + 1, oldEnd - newEnd);
  }

  const api = { cellText, displayText, toValue, columnKind, choices, rosterSheets, readTable, writeTable, SETTING_SHEETS };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.RosterSheet = api;
})(this);
