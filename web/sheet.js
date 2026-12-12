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

  /** 「26년명단」처럼 이름이 「명단」으로 끝나는 시트 목록과, 올해 시트(없으면 첫 시트)를 돌려준다. */
  function rosterSheets(workbook, year) {
    const all = workbook.worksheets.map(ws => ws.name);
    const names = all.filter(n => n.trim().endsWith("명단"));
    const list = names.length ? names : all;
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

    const rows = [];
    for (let r = 2; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      rows.push({ src: r, vals: headers.map((_, i) => cellText(row.getCell(i + 1).value)) });
    }
    while (rows.length && rows[rows.length - 1].vals.every(v => !v.trim())) rows.pop();
    return { headers, rows };
  }

  /** 새 글자를 원래 셀 종류에 맞춰 값으로 바꾼다 — 숫자였던 칸에 숫자를 넣으면 숫자로 둔다. */
  function toValue(text, original) {
    if (text === "") return null;
    if (typeof original === "number" && /^-?\d+(\.\d+)?$/.test(text)) return Number(text);
    return text;
  }

  /**
   * 화면 표를 워크시트에 쓴다. rows[i].src 는 원래 엑셀 행 번호(새 행이면 null).
   * 머리 밖 열과 셀 서식은 원래 행에서 그대로 옮기고, 글자가 바뀐 칸만 새 값으로 쓴다.
   */
  function writeTable(ws, table) {
    const { headers, rows } = table;
    const oldEnd = readTable(ws).rows.length + 1;
    const colCount = Math.max(headers.length, ws.columnCount);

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
          if (text !== cellText(orig ? orig.value : null)) cell.value = toValue(text, orig && orig.value);
        }
      }
    });

    const newEnd = rows.length + 1;
    if (oldEnd > newEnd) ws.spliceRows(newEnd + 1, oldEnd - newEnd);
  }

  const api = { cellText, rosterSheets, readTable, writeTable };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.RosterSheet = api;
})(this);
