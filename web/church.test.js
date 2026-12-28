const test = require("node:test");
const assert = require("node:assert/strict");
const ExcelJS = require("exceljs");
const { readTable } = require("./sheet.js");
const C = require("./church.js");

// src/test/.../ExcelReaderServiceTests.java 와 같은 입력
const JAVA_HEADERS = ["이름", "직분", "목장", "셀", "생년월일", "상태", "연락처", "행삶", "양육", "8월 출석현황"];
const JAVA_ROW = ["테스트사용자", "리더", "1목장", "테스트셀", "2000.8.10", "", "01012345678", "진행중", "완료", "출석"];

async function reload(wb) { const w = new ExcelJS.Workbook(); await w.xlsx.load(await wb.xlsx.writeBuffer()); return w; }

async function table(headers, ...rows) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("26년명단");
  ws.addRow(headers);
  rows.forEach(r => ws.addRow(r));
  const again = new ExcelJS.Workbook();
  await again.xlsx.load(await wb.xlsx.writeBuffer());
  const t = readTable(again.getWorksheet("26년명단"));
  return C.people(t.headers, t.rows.map(r => r.vals));
}

// Java 테스트(ExcelReaderServiceTests)와 같은 입력 → 같은 결과
const JAVA_PARITY = [
  ["명단: 이름 하나", ps => ps.map(p => p.name), ["테스트사용자"]],
  ["주보 2026-08-09 생일자", ps => C.weekBirthdays(ps, "2026-08-09"), ["테스트사용자(10일)"]],
  ["출석 2026-08: 셀·사람", ps => C.attendance(ps, 2026, 8).map(g => [g.cellName, g.members.map(m => m.name)]), [["테스트셀", ["테스트사용자"]]]],
  ["출석 행삶·양육(1/0 이 아니면 빈칸)", ps => C.attendance(ps, 2026, 8)[0].members.map(m => [m.action, m.training]), [["", ""]]],
];
for (const [name, fn, want] of JAVA_PARITY) {
  test(`Java 와 같음 — ${name}`, async () => assert.deepEqual(fn(await table(JAVA_HEADERS, JAVA_ROW)), want));
}

test("출석표 생일 — 숫자 생일 19961013·일련번호 45983 은 연도 두 자리.월.일", async () => {
  const a = await table(JAVA_HEADERS, Object.assign([...JAVA_ROW], { 4: 19961013 }));
  assert.equal(C.attendance(a, 2026, 8)[0].members[0].birthday, "96.10.13");
  const b = await table(JAVA_HEADERS, Object.assign([...JAVA_ROW], { 4: 45983 }));
  assert.equal(C.attendance(b, 2026, 8)[0].members[0].birthday, "25.11.22");
  assert.equal(C.birthdayYmd("2000.8.10"), "00.8.10");
  assert.equal(C.birthdayYmd("3.14"), "3.14");
  assert.equal(C.birthdayYmd("모름"), "모름");
});

test("생일 글자를 월.일 로", () => {
  assert.equal(C.birthdayMd("2000.8.10"), "8.10");
  assert.equal(C.birthdayMd("1995-03-14"), "3.14");
  assert.equal(C.birthdayMd("10/13"), "10.13");
  assert.equal(C.birthdayMd("모름"), "모름");
  assert.equal(C.birthdayMd(""), "");
});

test("주일·월 주일 목록", () => {
  assert.equal(C.sundayOf("2026-12-12"), "2026-12-13");
  assert.equal(C.sundayOf("2026-12-13"), "2026-12-13");
  assert.deepEqual(C.sundaysInMonth(2026, 8), ["2026-08-02", "2026-08-09", "2026-08-16", "2026-08-23", "2026-08-30"]);
  assert.equal(C.sundaysInYear(2026).length, 52);
});

const ORG_HEADERS = ["이름", "직분", "목장", "셀", "생일", "상태"];
const ORG_ROWS = [
  ["나목자", "목자", "1목장", "가셀", "", ""],
  ["가목자", "목자", "1목장", "가셀", "", ""],
  ["간사님", "간사/리더", "2목장", "나셀", "", ""],
  ["리더하나", "셀리더", "1목장", "가셀", "", ""],
  ["인턴둘", "인턴", "2목장", "나셀", "", "군입대"],
  ["보통", "", "1목장", "가셀", "", ""],
  ["새목자", "목자", "하늘목장", "다셀", "", ""],
];

test("주보 조직도: 목장별 간사·목자·셀리더·인턴 (1~3목장 고정 + 그 밖의 목장)", async () => {
  const t = C.teams(await table(ORG_HEADERS, ...ORG_ROWS));
  assert.deepEqual(t.map(x => [x.division, x.secretaries, x.pastors, x.leaders, x.interns]), [
    ["1목장", [], ["나목자", "가목자"], ["리더하나"], []],
    ["2목장", ["간사님"], [], ["간사님"], ["인턴둘"]],
    ["3목장", [], [], [], []],
    ["하늘목장", [], ["새목자"], [], []],
  ]);
});

test("대표기도 순번: 간사→목자→리더→인턴, 목장 순, 가나다 (상태 있는 사람 포함, 1~3목장만)", async () => {
  assert.deepEqual(C.rotation(await table(ORG_HEADERS, ...ORG_ROWS)), [
    "간사님 간사", "가목자 목자", "나목자 목자", "리더하나 리더", "인턴둘 인턴",
  ]);
});

test("대표기도 일정: 날짜 문구는 순번을 안 쓰고, 교체 뒤 이름 고침이 마지막", async () => {
  const ps = await table(ORG_HEADERS, ...ORG_ROWS);
  const cfg = C.emptyPrayerConfig();
  cfg.dateOverrides["2026-01-11"] = "신년 예배";
  cfg.swaps.push({ dateA: "2026-01-04", dateB: "2026-01-18" });
  cfg.nameOverrides["2026-01-25"] = "손님";
  const rows = C.schedule(ps, 2026, cfg);
  assert.deepEqual(rows.slice(0, 5).map(r => [r.iso, r.base, r.resolved]), [
    ["2026-01-04", "간사님 간사", "가목자 목자"],
    ["2026-01-11", "신년 예배", "신년 예배"],
    ["2026-01-18", "가목자 목자", "간사님 간사"],
    ["2026-01-25", "나목자 목자", "손님"],
    ["2026-02-01", "리더하나 리더", "리더하나 리더"],
  ]);
  const view = C.yearView(rows, cfg);
  assert.equal(view.left.length, 6);
  assert.equal(view.right[5].monthLabel, "12월");
  assert.equal(view.left[0].days[0].dayLabel, "4일");
  assert.equal(view.left[0].offeringText, "—");
  assert.equal(view.caption, "(*수정날짜: —.)");
  cfg.lastModifiedAt = "2026-12-12T16:00:00Z";
  assert.equal(C.yearView(rows, cfg).caption, "(*수정날짜: 2026.12.13.)");
});

test("주보 데이터: 날짜·헌금위원 월·대표기도·이번 주 생일자", async () => {
  const ps = await table(ORG_HEADERS, ["생일자", "", "1목장", "가셀", "1990-12-15", ""], ["쉼", "", "", "", "1990-12-14", "휴학"], ...ORG_ROWS);
  const cfg = C.emptyPrayerConfig();
  cfg.monthlyOffering["12"] = "김하나, 이둘";
  const b = C.bulletin(ps, "2026-12-10", cfg);
  assert.equal(b.date, "2026-12-13");
  assert.equal(b.year, "2026");
  assert.equal(b.offeringMonth, "12월");
  assert.deepEqual(b.offeringDates, ["6일", "13일", "20일", "27일"]);
  assert.equal(b.monthlyPrayers.length, 4);
  assert.equal(b.prayerLeader, C.schedule(ps, 2026, cfg).find(r => r.iso === "2026-12-13").resolved);
  assert.equal(b.offeringText, "김하나, 이둘");
  assert.deepEqual(b.birthdays, ["생일자(15일)"]);
});

test("출석: 상태 있는 사람·셀 없는 사람 빼고, 직분 순(간사→목자→리더→인턴→나머지), ◯/△", async () => {
  const g = C.attendance(await table(["이름", "직분", "셀", "상태", "행삶", "양육"],
    ["가", "", "A", "", 1, 0], ["나", "목자", "A", "", "", ""], ["다", "간사", "A", "", "", ""], ["라", "", "", "", "", ""], ["마", "", "B", "쉼", "", ""]), 2026, 8);
  assert.deepEqual(g.map(x => [x.cellName, x.attendanceMonth, x.members.map(m => m.name)]), [["A", "8월 출석현황", ["다", "나", "가"]]]);
  assert.deepEqual([g[0].members[2].action, g[0].members[2].training], ["◯", "△"]);
  assert.deepEqual(g[0].sundayDates, ["2일", "9일", "16일", "23일", "30일"]);
});

test("주보설정 시트: 키·값으로 쓰고 읽는다(그림 포함), 없으면 기본값", async () => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet("26년명단").addRow(["이름"]);
  wb.addWorksheet("다른시트").addRow(["그대로"]);
  assert.equal(C.readText(wb).values.headPastor, undefined);
  assert.equal(C.textValue({}, "headPastor"), "○○○ 목사");
  const png = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64"));
  C.writeText(wb, { values: { headPastor: "새 목사", notice_1: "줄1\n줄2" }, images: { logo: { buffer: png, extension: "png" } } });
  const again = new ExcelJS.Workbook();
  await again.xlsx.load(await wb.xlsx.writeBuffer());
  const t = C.readText(again);
  assert.equal(t.values.headPastor, "새 목사");
  assert.equal(t.values.notice_1, "줄1\n줄2");
  assert.equal(t.images.logo.extension, "png");
  assert.equal(Buffer.from(t.images.logo.buffer).length, png.length);
  assert.equal(t.images.illustration, undefined);
  assert.deepEqual(again.worksheets.map(w => w.name), ["26년명단", "다른시트", "주보설정"]);
  // 다시 써도 시트 자리는 그대로, 그림은 하나
  C.writeText(again, { values: { headPastor: "또" }, images: t.images });
  const third = new ExcelJS.Workbook();
  await third.xlsx.load(await again.xlsx.writeBuffer());
  assert.deepEqual(third.worksheets.map(w => w.name), ["26년명단", "다른시트", "주보설정"]);
  assert.equal(C.readText(third).values.headPastor, "또");
  assert.equal(third.getWorksheet("주보설정").getImages().length, 1);
  assert.equal(third.getWorksheet("다른시트").getCell("A1").value, "그대로");
});

test("대표기도설정 시트: 교체·날짜 문구·이름 고침·헌금위원·수정 시각을 행으로 쓰고 읽는다", async () => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet("26년명단");
  assert.deepEqual(C.readPrayer(wb), C.emptyPrayerConfig());
  const cfg = C.emptyPrayerConfig();
  cfg.swaps.push({ dateA: "2026-01-04", dateB: "2026-01-18" });
  cfg.dateOverrides["2026-09-27"] = "추석";
  cfg.nameOverrides["2026-01-25"] = "손님";
  cfg.monthlyOffering["3"] = "가, 나";
  cfg.lastModifiedAt = "2026-12-12T00:00:00.000Z";
  C.writePrayer(wb, cfg);
  const again = new ExcelJS.Workbook();
  await again.xlsx.load(await wb.xlsx.writeBuffer());
  assert.deepEqual(C.readPrayer(again), cfg);
  assert.equal(again.getWorksheet("대표기도설정").getCell("A1").value, "종류");
});

test("설정 바뀐 수: 키마다 하나", () => {
  assert.equal(C.diffCount({ a: "1", b: "2" }, { a: "1", b: "3", c: "" }), 1);
  assert.equal(C.diffCount({ a: "1" }, { b: "1" }), 2);
});

// 주보 문구 변경 수는 화면에 보이는 값(기본값 반영)으로 센다 — 처음 읽은 값 × 지금 값 → 변경 수
const TEXT_CHANGES = [
  ["설정 시트 없음 · 기본 광고 4 를 지움", {}, { notice_4: "" }, 1],
  ["설정 시트 없음 · 기본 연락처를 비움", {}, { contact2: "" }, 1],
  ["설정 시트 없음 · 기본값과 같은 글을 다시 적음", {}, { worship_team: "Mountain movers" }, 0],
  ["시트에 있던 값을 그대로 둠", { headPastor: "가" }, { headPastor: "가" }, 0],
  ["시트에 있던 값을 고침", { headPastor: "가" }, { headPastor: "나" }, 1],
];
for (const [name, orig, now, want] of TEXT_CHANGES) test(`주보 문구 변경 수 — ${name}`, () => assert.equal(C.textChanges(orig, now), want));

test("기본값을 지우고 저장 → 다시 읽으면 지운 상태가 남고 변경 수 0", async () => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet("26년명단").addRow(["이름"]);
  const now = { notice_4: "", contact2: "" };
  C.writeText(wb, { values: now, images: {} });
  const back = C.readText(await reload(wb));
  assert.equal(C.notices(back.values).length, 3);
  assert.equal(C.textValue(back.values, "contact2"), "");
  assert.equal(C.textChanges(back.values, now), 0);
});

test("그림을 빼고 새로 넣고 저장을 10번 — 파일 안 그림(media) 수 = 시트에 보이는 그림 수, 다른 시트 그림은 그대로", async () => {
  const png = n => ({ buffer: Buffer.from([0x89, 0x50, 0x4e, 0x47, n]), extension: "png" });
  let wb = new ExcelJS.Workbook();
  const other = wb.addWorksheet("26년명단");
  other.addRow(["이름"]);
  other.addImage(wb.addImage(png(99)), { tl: { col: 1, row: 1 }, ext: { width: 10, height: 10 } });
  C.writeText(wb, { values: {}, images: { logo: png(1), illustration: png(2) } });
  for (let i = 0; i < 10; i++) {
    wb = await reload(wb);
    const t = C.readText(wb);
    delete t.images.illustration;
    t.images.illustration2 = png(10 + i);
    C.writeText(wb, t);
    t.images.illustration = t.images.illustration2;   // 다음 회차도 같은 키로 빼고 넣는다
    delete t.images.illustration2;
  }
  const last = await reload(wb);
  assert.equal(last.media.length, 3);
  assert.equal(Buffer.from(last.getImage(last.getWorksheet("26년명단").getImages()[0].imageId).buffer).at(-1), 99);
  const t = C.readText(last);
  assert.deepEqual(Object.keys(t.images).sort(), ["illustration2", "logo"]);
  assert.equal(Buffer.from(t.images.illustration2.buffer).at(-1), 19);
});

test("대표기도설정 시트 키가 날짜(YYYY-MM-DD)가 아니면 버린다", async () => {
  const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet("대표기도설정");
  ws.addRow(["종류", "키", "값"]);
  ws.addRow(["날짜 문구", 'x"><img id="p" src="x">', "추석"]);
  ws.addRow(["날짜 문구", "2026-09-27", "추석"]);
  ws.addRow(["이름 고침", 'y"><b>B</b>', "손님"]);
  ws.addRow(["교체", "2026-01-04", "<b>"]);
  const cfg = C.readPrayer(await reload(wb));
  assert.deepEqual(cfg.dateOverrides, { "2026-09-27": "추석" });
  assert.deepEqual(cfg.nameOverrides, {});
  assert.deepEqual(cfg.swaps, []);
});

test("대표기도설정 날짜를 0 없이 적어도(2026-9-27) 같은 날짜로 읽는다", async () => {
  const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet("대표기도설정");
  ws.addRow(["종류", "키", "값"]);
  ws.addRow(["날짜 문구", "2026-9-27", "추석"]);
  ws.addRow(["교체", "2026-1-4", "2026-1-11"]);
  const cfg = C.readPrayer(await reload(wb));
  assert.deepEqual(cfg.dateOverrides, { "2026-09-27": "추석" });
  assert.deepEqual(cfg.swaps, [{ dateA: "2026-01-04", dateB: "2026-01-11" }]);
});

test("광고 번호가 아주 크면(notice_9999999999) 목록을 그만큼 만들지 않는다", () => {
  const n = C.noticeCount({ notice_9999999999: "x", notice_12: "y" });
  assert.equal(n, 12);
  assert.ok(C.notices({ notice_9999999999: "x" }).length < 200);
});

// 생일 글자 → [월.일, 출석표 생일, 2026-10-11 주 생일자에 드나]. 한 함수(birthdayParts)를 셋이 같이 쓴다
const BIRTHDAYS = [
  ["1996.10.13", "10.13", "96.10.13", true],
  ["1996.10.13.", "10.13", "96.10.13", true],
  ["1996. 10. 13.", "10.13", "96.10.13", true],
  ["10.13.", "10.13", "10.13", true],
  ["96.10.13", "10.13", "96.10.13", true],
  ["1996-10-13", "10.13", "96.10.13", true],
  ["10/13", "10.13", "10.13", true],
  ["모름", "모름", "모름", false],
];
for (const [v, md, ymd, hit] of BIRTHDAYS) test(`생일 ${JSON.stringify(v)}`, () => {
  assert.equal(C.birthdayMd(v), md);
  assert.equal(C.birthdayYmd(v), ymd);
  assert.equal(C.weekBirthdays([{ name: "가", status: "", birthday: C.birthdayMd(v) }], "2026-10-11").length, hit ? 1 : 0);
});

test("해를 넘는 주(2025-12-28 ~ 2026-01-03)의 1월 생일자도 넣는다", () => {
  const ps = [{ name: "가", status: "", birthday: "1.2" }, { name: "나", status: "", birthday: "12.30" }, { name: "다", status: "", birthday: "1.4" }];
  assert.deepEqual(C.weekBirthdays(ps, "2025-12-28"), ["가(2일)", "나(30일)"]);
});

// 열 고르기 정본(colOf): 같은 이름 열이 먼저, 없으면 낱말이 든 마지막 열 — 머리글 × 낱말 → 열
const COLS = [
  [["이름", "목장", "셀", "직분", "상태", "셀장 메모"], ["셀"], 2],
  [["이름", "목장", "셀", "상태", "상태 메모"], ["상태"], 3],
  [["이름", "생년월일", "핸드폰"], ["연락처", "핸드폰", "전화"], 2],
  [["이름", "1목장", "2목장"], ["목장"], 2],
  [["이름"], ["셀"], -1],
];
for (const [h, words, want] of COLS) test(`열 고르기 ${words} in ${h}`, () => assert.equal(C.colOf(h, ...words), want));

test("머리글에 「셀장 메모」·「상태 메모」가 있어도 출석표는 셀·상태 열로 묶는다", () => {
  const ps = C.people(["이름", "목장", "셀", "상태", "상태 메모", "셀장 메모"], [["가", "1목장", "가셀", "", "메모", "메모"]]);
  assert.deepEqual(C.attendance(ps, 2026, 8).map(g => [g.cellName, g.members.map(m => m.name)]), [["가셀", ["가"]]]);
});

// 직분 판정 정본(roles): 직분 글자 → 역할 목록. 주보 조직도·대표기도 순번·출석 순서·인원 관리 조직도가 같이 쓴다
const ROLE_CASES = [["목자/리더", ["목자", "리더"]], ["셀리더", ["리더"]], ["간사, 인턴", ["간사", "인턴"]], ["목자, 부목자", ["목자"]], ["", []], ["집사", []]];
for (const [pos, want] of ROLE_CASES) test(`직분 ${JSON.stringify(pos)} → 역할`, () => assert.deepEqual(C.roles(pos), want));

test("「목자/리더」 — 주보 조직도는 목자·셀리더 둘 다, 순번은 목자, 출석은 목자 순서", () => {
  const ps = C.people(["이름", "직분", "목장", "셀"], [["가", "목자/리더", "1목장", "A"], ["나", "인턴", "1목장", "A"]]);
  const t = C.teams(ps)[0];
  assert.deepEqual([t.pastors, t.leaders], [["가"], ["가"]]);
  assert.deepEqual(C.rotation(ps), ["가 목자", "나 인턴"]);
  assert.deepEqual(C.attendance(ps, 2026, 8)[0].members.map(m => m.name), ["가", "나"]);
});

test("주보 1쪽 기본 문구가 서버 정본(TextConfigService.createDefaultConfig)과 같다 — 개인정보 칸 제외", () => {
  const java = require("fs").readFileSync(require("path").join(__dirname, "../src/main/java/com/saeanyang/management/service/TextConfigService.java"), "utf8");
  const pairs = [...java.matchAll(/config\.set(\w+)\("([^"]*)"\)|put\("(\w+)", "([^"]*)"\)/g)]
    .map(m => (m[1] ? [m[1][0].toLowerCase() + m[1].slice(1), m[2]] : [m[3], m[4]]));
  assert.ok(pairs.length >= 14);
  // 사람 이름·전화·계좌가 든 칸은 공개 페이지라 일부러 ○○○ 예시로 바꿨다 — 그 칸만 빼고 같다
  for (const [k, v] of pairs) if (!C.textValue({}, k).includes("○○○")) assert.equal(C.textValue({}, k), v, k);
});

test("기본 문구에 개인 전화번호·계좌가 없다", () => {
  for (const f of C.TEXT_FIELDS) assert.ok(!/010-(?!0000)\d{3,4}-\d{4}|(?!0000-0000)\d{4}-\d{4}-\d{4}/.test(f.def), f.key);
});

test("매주 바뀌는 일러스트 — 같은 주는 같은 그림, n주 한 바퀴 안에서는 겹치지 않음, 목록이 비면 없음", () => {
  const l = ["a", "b", "c", "d", "e"];
  assert.equal(C.weeklyPick(l, "2026-12-10"), C.weeklyPick(l, "2026-12-13"));   // 목요일 → 그 주 주일
  const sundays = Array.from({ length: 40 }, (_, i) => new Date(Date.UTC(2026, 0, 4) + i * 7 * 864e5).toISOString().slice(0, 10));
  const picks = sundays.map(d => C.weeklyPick(l, d));
  const week0 = Math.floor(Date.UTC(2026, 0, 4) / (7 * 864e5));
  for (let i = 0; i < picks.length; i++) if ((week0 + i) % 5 === 0 && i + 5 <= picks.length) assert.equal(new Set(picks.slice(i, i + 5)).size, 5, sundays[i]);
  assert.ok(picks.some((p, i) => p !== l[(week0 + i) % 5]), "이름 순서대로만 나오면 무작위가 아니다");
  assert.equal(C.weeklyPick([], "2026-12-13"), "");
  assert.equal(C.weeklyPick(["x"], "2026-12-13"), "x");
});

test("일러스트 여러 장 — 키 순서·다음 키·주보설정 시트에 저장하고 다시 읽기", async () => {
  assert.deepEqual(C.illustrationKeys({ illustration10: 1, logo: 1, illustration: 1, illustration2: 1 }), ["illustration", "illustration2", "illustration10"]);
  assert.equal(C.nextIllustrationKey({}), "illustration");
  assert.equal(C.nextIllustrationKey({ illustration: 1, illustration3: 1 }), "illustration4");
  const png = n => ({ buffer: Buffer.from([0x89, 0x50, 0x4e, 0x47, n]), extension: "png" });
  const wb = new ExcelJS.Workbook();
  C.writeText(wb, { values: {}, images: { logo: png(1), illustration: png(2), illustration2: png(3), illustration3: png(4) } });
  const back = C.readText(await reload(wb));
  assert.deepEqual(Object.keys(back.images).sort(), ["illustration", "illustration2", "illustration3", "logo"]);
  assert.equal(Buffer.from(back.images.illustration3.buffer).at(-1), 4);
});
