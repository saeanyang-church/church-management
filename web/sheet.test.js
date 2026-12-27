const test = require("node:test");
const assert = require("node:assert/strict");
const ExcelJS = require("exceljs");
const { readTable, writeTable, rosterSheets, cellText } = require("./sheet.js");

async function sampleBook() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("26년명단");
  ws.addRow(["이름", "셀", "생일", "번호", "합계"]);
  ws.addRow(["가", "1셀", new Date(Date.UTC(1995, 2, 14)), 101, { formula: "D2*2", result: 202 }]);
  ws.addRow(["나", "1셀", null, 102, null]);
  ws.addRow(["다", "2셀", null, 103, null]);
  ws.getCell("A2").font = { bold: true };
  ws.getCell("F2").value = "머리 밖 열";
  wb.addWorksheet("주보설정").addRow(["건드리면 안 됨"]);
  // 저장했다 다시 여는 것과 같은 상태로 만든다
  const out = new ExcelJS.Workbook();
  await out.xlsx.load(await wb.xlsx.writeBuffer());
  return out;
}

async function roundTrip(wb) {
  const again = new ExcelJS.Workbook();
  await again.xlsx.load(await wb.xlsx.writeBuffer());
  return again;
}

test("명단 시트를 표로 읽는다", async () => {
  const wb = await sampleBook();
  assert.deepEqual(rosterSheets(wb, 2026), { names: ["26년명단"], defaultName: "26년명단" });
  // 「…명단」 시트가 없으면 모든 시트가 후보 — 주보설정·대표기도설정은 빼고
  const plain = new ExcelJS.Workbook();
  ["Sheet1", "주보설정", "대표기도설정"].forEach(n => plain.addWorksheet(n));
  assert.deepEqual(rosterSheets(plain, 2026), { names: ["Sheet1"], defaultName: "Sheet1" });
  const t = readTable(wb.getWorksheet("26년명단"));
  assert.deepEqual(t.headers, ["이름", "셀", "생일", "번호", "합계"]);
  assert.deepEqual(t.rows.map(r => r.vals), [
    ["가", "1셀", "1995-03-14", "101", "202"],
    ["나", "1셀", "", "102", ""],
    ["다", "2셀", "", "103", ""],
  ]);
});

test("고친 칸만 바뀌고 셀 종류·서식·다른 시트·머리 밖 열은 남는다", async () => {
  const wb = await sampleBook();
  const ws = wb.getWorksheet("26년명단");
  const t = readTable(ws);
  t.rows[1].vals[1] = "3셀";         // 나: 셀 변경
  t.rows[2].vals[3] = "999";         // 다: 숫자 칸에 숫자
  writeTable(ws, t);

  const back = await roundTrip(wb);
  const w2 = back.getWorksheet("26년명단");
  assert.deepEqual(readTable(w2).rows.map(r => r.vals[1]), ["1셀", "3셀", "2셀"]);
  assert.equal(w2.getCell("D4").value, 999);
  assert.ok(w2.getCell("C2").value instanceof Date, "날짜 칸은 날짜로 남는다");
  assert.equal(w2.getCell("E2").value.formula, "D2*2", "제자리 행의 수식은 남는다");
  assert.equal(w2.getCell("A2").font.bold, true);
  assert.equal(w2.getCell("F2").value, "머리 밖 열");
  assert.equal(back.getWorksheet("주보설정").getCell("A1").value, "건드리면 안 됨");
});

test("행을 지우고 끼워 넣으면 아래 행이 따라 움직인다", async () => {
  const wb = await sampleBook();
  const ws = wb.getWorksheet("26년명단");
  const t = readTable(ws);
  const [ga, , da] = t.rows;
  writeTable(ws, {
    headers: t.headers,
    rows: [da, { src: null, vals: ["새", "1셀", "", "7", ""] }, ga], // 나 삭제, 순서 바꿈, 새 행
  });

  const w2 = (await roundTrip(wb)).getWorksheet("26년명단");
  const rows = readTable(w2).rows.map(r => r.vals);
  assert.deepEqual(rows.map(v => v[0]), ["다", "새", "가"]);
  assert.equal(rows[2][2], "1995-03-14", "옮긴 행의 날짜도 따라간다");
  assert.equal(w2.getCell("A4").font.bold, true, "옮긴 행의 서식도 따라간다");
  assert.equal(w2.getCell("F4").value, "머리 밖 열", "머리 밖 열도 행과 함께 옮긴다");
  assert.equal(w2.getCell("E4").value, 202, "옮긴 행의 수식은 결과 값이 된다");
  assert.equal(w2.getCell("A5").value, null, "지운 만큼 끝 행이 비워진다");
});

test("칸 종류별로 화면 글자와 엑셀 값을 오간다", () => {
  const { displayText, toValue, columnKind } = require("./sheet.js");
  assert.equal(columnKind("생년월일"), "date");
  assert.equal(columnKind("행삶"), "mark");
  assert.equal(columnKind("이름"), null);
  const { choices } = require("./sheet.js");
  // [열 이름, 고르기 창 값] — 목장·셀·직분·상태는 쓰인 값, 행삶·양육은 ◯/△, 그 밖은 입력
  for (const [h, want] of [["직분", ["리더"]], ["목장", ["리더"]], ["셀", ["리더"]], ["상태", ["리더"]], ["행삶", ["◯", "△"]], ["생년월일", null], ["이름", null]]) {
    assert.deepEqual(choices(columnKind(h), ["리더"]), want, `${h} 고르기 값`);
  }
  // [칸 종류, 엑셀 값, 화면 글자, 새로 입력한 글자, 다시 쓸 값]
  const cases = [
    ["date", 45983, "2025-11-22", "2025-11-23", 45984],            // 날짜 일련번호는 일련번호로
    ["date", 19961013, "1996-10-13", "1996.10.14", 19961014],       // 19961013 꼴은 그 꼴로
    ["date", new Date(Date.UTC(1995, 2, 14)), "1995-03-14", "1995-03-15", new Date(Date.UTC(1995, 2, 15))],
    ["date", "2000.1.15", "2000.1.15", "2000.1.16", "2000.1.16"],   // 글자는 글자로
    ["mark", 1, "◯", "△", 0],
    ["mark", 0, "△", "o", 1],
    ["mark", "1", "◯", "완료", "1"],                                  // 글자 1 은 글자로
    ["mark", null, "", "◯", 1],
    [null, 1, "1", "2", 2],
  ];
  for (const [kind, value, shown, typed, written] of cases) {
    assert.equal(displayText(value, kind), shown, `${kind} ${value} 보이기`);
    assert.deepEqual(toValue(typed, value, kind), written, `${kind} ${value} ← ${typed}`);
  }
});

test("셀 값 종류별 글자", () => {
  assert.equal(cellText({ richText: [{ text: "가" }, { text: "나" }] }), "가나");
  assert.equal(cellText({ text: "링크", hyperlink: "x" }), "링크");
  assert.equal(cellText(true), "TRUE");
  assert.equal(cellText(null), "");
});
