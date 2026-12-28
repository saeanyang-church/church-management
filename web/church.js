// 주보·출석·대표기도 계산 — 명단 표(글자) → 화면 데이터, 설정 시트 ↔ 설정 값.
// DOM 을 쓰지 않는다. 브라우저(window.Church)와 node 테스트(require)가 같이 쓴다.
// 정본: src/main/java/.../service/ExcelReaderService · RepresentativePrayerService · TextConfigService 와 같은 규칙.
(function (root) {
  "use strict";
  const S = typeof module !== "undefined" && module.exports ? require("./sheet.js") : root.RosterSheet;

  // ── 날짜 (모두 UTC 자정, ISO 글자 YYYY-MM-DD) ──
  const DAY = 86400000;
  const pad = n => String(n).padStart(2, "0");
  const toIso = t => { const d = new Date(t); return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`; };
  const parseIso = iso => Date.parse(iso + "T00:00:00Z");
  const dayOf = iso => new Date(parseIso(iso)).getUTCDate();
  const monthOf = iso => new Date(parseIso(iso)).getUTCMonth() + 1;
  const yearOf = iso => new Date(parseIso(iso)).getUTCFullYear();

  /** 그날을 포함해 다가오는 주일 */
  function sundayOf(iso) {
    const t = parseIso(iso);
    return toIso(t + ((7 - new Date(t).getUTCDay()) % 7) * DAY);
  }
  /** 매주 바뀌는 그림: 주일 날짜로 목록에서 무작위로 한 장. 같은 주는 늘 같은 그림(인쇄·다시 열기에도),
   *  n장이면 n주 한 바퀴마다 순서를 새로 섞어 한 바퀴 안에서는 같은 그림이 두 번 나오지 않는다 */
  function weeklyPick(list, iso) {
    const n = list ? list.length : 0;
    if (!n) return "";
    const week = Math.floor(parseIso(sundayOf(iso)) / (7 * DAY)), cycle = Math.floor(week / n), pos = week - cycle * n;
    let s = Math.imul(cycle, 2654435761) >>> 0;
    const rnd = () => { s = (Math.imul(s ^ (s >>> 15), 2246822507) + 0x9e3779b9) >>> 0; return s / 4294967296; };
    const order = list.map((_, i) => i);
    for (let i = n - 1; i > 0; i--) { const j = Math.floor(rnd() * (i + 1)); [order[i], order[j]] = [order[j], order[i]]; }
    return list[order[pos]];
  }
  function sundaysBetween(from, to) {
    const out = [];
    for (let t = parseIso(sundayOf(toIso(from))); t <= to; t += 7 * DAY) out.push(toIso(t));
    return out;
  }
  const sundaysInMonth = (y, m) => sundaysBetween(Date.UTC(y, m - 1, 1), Date.UTC(y, m, 0));
  const sundaysInYear = y => sundaysBetween(Date.UTC(y, 0, 1), Date.UTC(y, 11, 31));
  const dayLabel = iso => `${monthOf(iso)}월 ${dayOf(iso)}일`;

  // ── 명단 표 → 사람 ──
  const ROLES = ["간사", "목자", "리더", "인턴"];
  const MOKJANGS = ["1목장", "2목장", "3목장"];
  const num = s => /^\d+$/.test(s.trim()) ? parseInt(s, 10) : NaN;

  /** 생일 글자 → { y(적힌 글자 그대로, 없으면 ""), m, d } — 읽지 못하면 null. 생일을 읽는 곳은 모두 이 함수를 거친다.
   *  ExcelReaderService.getBirthdayValue 처럼 . - / 로 나누고 끝의 「.」·공백은 버린다(「1996. 10. 13.」 = 한국어 엑셀 날짜 글자) */
  function birthdayParts(text) {
    const p = (text || "").trim().replace(/[.\s]+$/, "").split(/[-./]/).map(x => x.trim());
    const [y, m, d] = p.length === 3 ? p : p.length === 2 ? ["", ...p] : [];
    return y != null && /^\d*$/.test(y) && !isNaN(num(m)) && !isNaN(num(d)) ? { y, m: num(m), d: num(d) } : null;
  }
  /** 생일 글자를 「월.일」로. 읽지 못하면 그대로 */
  function birthdayMd(text) {
    const b = birthdayParts(text);
    return b ? `${b.m}.${b.d}` : (text || "").trim();
  }
  /** 출석표 생일: 연도가 있으면 「96.10.13」(연도 두 자리 — 두 자리로 적었으면 그대로), 없으면 월.일 */
  function birthdayYmd(text) {
    const b = birthdayParts(text), yy = b && (b.y.length === 4 ? b.y.slice(2) : b.y.length === 2 ? b.y : "");
    return yy ? `${yy}.${b.m}.${b.d}` : birthdayMd(text);
  }

  /** 직분 칸을 , / 로 나눠 간사·목자·리더·인턴이 든 것만 */
  const parsePositions = s => (s || "").split(/[,/]/).map(x => x.trim()).filter(x => x && ROLES.some(r => x.includes(r)));
  /** 직분 글자 → 맡은 역할(ROLES 순서, 겹침 없음). 「목자/리더」 → [목자, 리더] · 「셀리더」 → [리더].
   *  주보 조직도·대표기도 순번·출석 순서·인원 관리 조직도가 모두 이 결과만 쓴다 */
  const roles = s => { const ps = parsePositions(s); return ROLES.filter(r => ps.some(p => p.includes(r))); };

  /** 머리글에서 열 고르기 — 낱말과 같은 이름 열이 먼저(「셀」과 「셀장 메모」가 함께 있으면 「셀」),
   *  없으면 낱말이 든 마지막 열(Java 와 같이 뒤에 나온 열이 이긴다). 명단·조직도·출석표가 모두 이 함수를 쓴다 */
  function colOf(headers, ...words) {
    const exact = headers.findIndex(h => words.includes(h.trim()));
    if (exact >= 0) return exact;
    let c = -1;
    headers.forEach((h, i) => { if (words.some(w => h.trim().includes(w))) c = i; });
    return c;
  }
  const COL_WORDS = {
    name: ["이름"], position: ["직분"], group: ["목장"], cell: ["셀"], birthday: ["생일", "생년월일"], status: ["상태"],
    phone: ["연락처", "핸드폰", "전화"], action: ["행삶"], training: ["양육"],
  };
  /** 명단 머리글 → { name, position, group, cell, … : 열 번호(없으면 -1) } */
  const columns = headers => Object.fromEntries(Object.entries(COL_WORDS).map(([k, w]) => [k, colOf(headers, ...w)]));

  /** 명단 표(머리글·행 글자) → 사람 목록. 이름이 빈 행은 버린다 */
  function people(headers, rows) {
    const col = columns(headers);
    if (col.name < 0) return [];
    const at = (vals, k) => (col[k] >= 0 ? (vals[col[k]] || "").trim() : "");
    // ri = 넘겨받은 행 목록 안 위치 — 화면에서 고친 값을 그 행에 되돌려 쓸 때 쓴다
    return rows.map((vals, ri) => [vals, ri]).filter(([vals]) => at(vals, "name")).map(([vals, ri]) => ({
      ri, name: at(vals, "name"), position: at(vals, "position"), roles: roles(at(vals, "position")),
      group: at(vals, "group"), cell: at(vals, "cell"), birthday: birthdayMd(at(vals, "birthday")), birthdayFull: birthdayYmd(at(vals, "birthday")), status: at(vals, "status"),
      phone: at(vals, "phone"), action: at(vals, "action"), training: at(vals, "training"),
      hasCell: col.cell >= 0,
    }));
  }

  // ── 주보 ──
  const mokjangKey = g => (g.includes("1") ? "1목장" : g.includes("2") ? "2목장" : g.includes("3") ? "3목장" : "");

  /** 조직도 표: 1~3목장(목장 이름에 든 숫자로) + 그 밖의 이름을 가진 목장. 직분이 있는 사람만 */
  function teams(ps) {
    const map = new Map(MOKJANGS.map(m => [m, []]));
    ps.filter(p => p.roles.length && p.group).forEach(p => {
      const k = mokjangKey(p.group) || p.group;
      if (!map.has(k)) map.set(k, []);
      map.get(k).push(p);
    });
    const extra = [...map.keys()].filter(k => !MOKJANGS.includes(k)).sort((a, b) => a.localeCompare(b, "ko", { numeric: true }));
    return [...MOKJANGS, ...extra].map(division => {
      const t = { division, secretaries: [], pastors: [], leaders: [], interns: [] };
      const list = { 간사: t.secretaries, 목자: t.pastors, 리더: t.leaders, 인턴: t.interns };
      map.get(division).forEach(p => p.roles.forEach(r => list[r].push(p.name)));
      return t;
    });
  }

  /** 그 주(주일~토요일) 생일자 「이름(15일)」. 상태가 있는 사람은 뺀다. 12월 말 주는 다음 해 1월 초도 본다 */
  function weekBirthdays(ps, sunday) {
    const start = parseIso(sunday), end = start + 6 * DAY, y = yearOf(sunday);
    return ps.filter(p => !p.status && p.birthday).flatMap(p => {
      const b = birthdayParts(p.birthday);
      if (!b) return [];
      const { m: mm, d: dd } = b;
      const hit = [y, y + 1].some(yy => {
        const t = Date.UTC(yy, mm - 1, dd);
        if (new Date(t).getUTCDate() !== dd || new Date(t).getUTCMonth() !== mm - 1) return false;   // 없는 날짜
        return t >= start && t <= end;
      });
      return hit ? [`${p.name}(${dd}일)`] : [];
    });
  }

  // ── 대표기도 ──
  const emptyPrayerConfig = () => ({ swaps: [], dateOverrides: {}, nameOverrides: {}, monthlyOffering: {}, lastModifiedAt: "" });

  const primaryRole = p => p.roles[0] || null;

  /** 기본 순번: 간사 → 목자 → 리더 → 인턴, 같은 직분은 1→2→3목장, 같은 목장은 가나다 */
  function rotation(ps) {
    const out = [];
    for (const role of ROLES) for (const mok of MOKJANGS) {
      ps.filter(p => mokjangKey(p.group) === mok && primaryRole(p) === role)
        .sort((a, b) => a.name.localeCompare(b.name, "ko", { sensitivity: "base" }))
        .forEach(p => out.push(`${p.name} ${role}`));
    }
    return out;
  }

  /** 한 해 주일마다 [순번(base) → 교체(swap) → 이름 고침(nameOverride)] 을 적용한 담당 */
  function schedule(ps, year, cfg) {
    const rot = rotation(ps), sundays = sundaysInYear(year);
    const base = new Map();
    let i = 0;
    sundays.forEach(s => {
      if (s in cfg.dateOverrides) base.set(s, cfg.dateOverrides[s]);   // 특수 문구(추석 등) — 순번을 쓰지 않는다
      else base.set(s, rot.length ? rot[i++ % rot.length] : "-");
    });
    const res = new Map(base);
    cfg.swaps.forEach(({ dateA, dateB }) => {
      if (res.has(dateA) && res.has(dateB)) { const a = res.get(dateA); res.set(dateA, res.get(dateB)); res.set(dateB, a); }
    });
    Object.entries(cfg.nameOverrides).forEach(([d, v]) => { if (res.has(d) && v && v.trim()) res.set(d, v); });
    return sundays.map(iso => ({ iso, label: dayLabel(iso), base: base.get(iso), resolved: res.get(iso) }));
  }

  const offeringFor = (cfg, m) => { const v = cfg.monthlyOffering[String(m)]; return v && v.trim() ? v : "—"; };
  const SEOUL_DAY = new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Seoul", year: "numeric", month: "2-digit", day: "2-digit" });

  /** 연간 표: 1~6월 / 7~12월 */
  function yearView(rows, cfg) {
    const t = Date.parse(cfg.lastModifiedAt || "");
    const caption = isNaN(t) ? "(*수정날짜: —.)" : `(*수정날짜: ${SEOUL_DAY.format(t).replace(/-/g, ".")}.)`;
    const months = Array.from({ length: 12 }, (_, i) => {
      const m = i + 1;
      const days = rows.filter(r => monthOf(r.iso) === m).map(r => ({
        iso: r.iso, dayLabel: `${dayOf(r.iso)}일`, fullLabel: r.label, prayer: r.resolved, base: r.base, changed: r.base !== r.resolved,
      }));
      return { month: m, monthLabel: `${m}월`, offeringText: offeringFor(cfg, m), days };
    });
    return { caption, left: months.slice(0, 6), right: months.slice(6) };
  }

  /** 주보 화면 데이터 (BulletinController.showBulletin) */
  function bulletin(ps, dateIso, cfg) {
    const sunday = sundayOf(dateIso), y = yearOf(sunday), m = monthOf(sunday);
    const resolved = new Map(schedule(ps, y, cfg).map(r => [r.iso, r.resolved]));
    const month = sundaysInMonth(y, m);
    const leader = resolved.get(sunday);
    const offering = offeringFor(cfg, m);
    return {
      date: sunday, year: String(y), offeringMonth: `${m}월`, offeringDates: month.map(s => `${dayOf(s)}일`),
      teams: teams(ps), birthdays: weekBirthdays(ps, sunday),
      prayerLeader: leader && leader !== "-" ? leader : "-",
      monthlyPrayers: month.map(s => resolved.get(s) || "-"),
      offeringText: offering === "—" ? "-" : offering,
    };
  }

  // ── 출석 ──
  const priority = pos => { const r = roles(pos)[0]; return r ? ROLES.indexOf(r) + 1 : 9999; };
  const mark = v => (v === "1" || v === "◯" ? "◯" : v === "0" || v === "△" ? "△" : "");

  /** 셀별 출석표. 상태가 있는 사람·셀이 빈 사람은 뺀다. 셀은 명단에 나온 순서, 사람은 직분 순 */
  function attendance(ps, y, m) {
    if (!ps.length || !ps[0].hasCell) return [];
    const cells = new Map();
    ps.filter(p => !p.status && p.cell).forEach(p => {
      if (!cells.has(p.cell)) cells.set(p.cell, []);
      cells.get(p.cell).push({ ri: p.ri, name: p.name, birthday: p.birthdayFull, phone: p.phone, action: mark(p.action), training: mark(p.training), position: p.position });
    });
    const sundayDates = sundaysInMonth(y, m).map(s => `${dayOf(s)}일`);
    return [...cells].map(([cellName, members]) => ({
      cellName, attendanceMonth: `${m}월 출석현황`, sundayDates,
      members: members.sort((a, b) => priority(a.position) - priority(b.position)),
    }));
  }

  // ── 주보 문구 (TextConfigService 키 · 기본값) ──
  // 공개 페이지라 사람 이름·전화·계좌는 기본값에 두지 않는다(○○○ 예시). 실제 값은 ⚙ 설정에서 적으면 엑셀 「주보설정」 시트에 남는다
  const TEXT_FIELDS = [
    ["1쪽 조직도", "headPastor", "담당목사", "○○○ 목사"],
    ["1쪽 조직도", "director", "디렉터", "○○○ 사모"],
    ["1쪽 조직도", "advisors", "고문", "○○○ 장로, ○○○ 장로"],
    ["1쪽 조직도", "newYouthLeader", "새청년 담당", "○○○, ○○○"],
    ["1쪽 조직도", "worshipLeader", "찬양팀 리더", "○○○ 간사"],
    ["1쪽 안내", "worshipInfo1", "예배 안내 1", "카리스 청년 예배 : 주일 낮 12:30 3층 본당"],
    ["1쪽 안내", "worshipInfo2", "예배 안내 2", "청년 금요 회복 예배 : 금요일 저녁 8:30 3층 본당"],
    ["1쪽 안내", "wayToChurch1", "오시는 길 1", "1호선 관악역 하차 후 예술공원 방면 도보 10분"],
    ["1쪽 안내", "wayToChurch2", "오시는 길 2", "버스 : 1, 20, 51, 5530, 5713, 5625, 5626"],
    ["1쪽 안내", "contact1", "연락처 1", "교회 : 031-472-5670"],
    ["1쪽 안내", "contact2", "연락처 2", "○○○ 간사 : 010-0000-0000"],
    ["1쪽 표어", "sloganLabel", "표어 제목", "새안양 교회 표어"],
    ["1쪽 표어", "sloganTitle", "표어", "우리가 넉넉히 이기리라"],
    ["2쪽 예배 순서", "worship_songs", "찬양", "나의 피난처 예수\n왕이신 하나님\n높으신 주\n성령의 불타는 교회\n다시한번"],
    ["2쪽 예배 순서", "worship_team", "찬양 담당", "Mountain movers"],
    ["2쪽 예배 순서", "prayer_topic", "대표기도 내용", ""],
    ["2쪽 예배 순서", "scripture_reading", "성경 봉독", "마태복음 6장 27~34절"],
    ["2쪽 예배 순서", "scripture_reader", "성경 봉독 담당", "다함께"],
    ["2쪽 예배 순서", "sermon_title", "말씀 제목", "염려를 이기는 믿음"],
    ["2쪽 예배 순서", "sermon_pastor", "말씀 전하는 분", "○○○ 목사"],
    ["2쪽 예배 순서", "offering_song", "헌금 찬양", "-"],
    ["2쪽 예배 순서", "offering_team", "헌금 담당", "Mountain movers"],
    ["2쪽 예배 순서", "announcement_content", "환영 및 광고 내용", ""],
    ["2쪽 예배 순서", "announcement_leader", "환영 및 광고 담당", "○○○ 간사"],
    ["2쪽 예배 순서", "closing_prayer_content", "마침기도 내용", ""],
    ["2쪽 예배 순서", "closing_prayer_leader", "마침기도 담당", "○○○ 사모"],
    ["2쪽 예배 순서", "cell_meeting_content", "셀 모임 내용", ""],
    ["2쪽 예배 순서", "cell_meeting_participants", "셀 모임 대상", "다함께"],
    ["2쪽 아래", "offering_account", "회비 계좌", "(은행) 0000-0000-0000 ○○○"],
    ["2쪽 아래", "cell_meeting_schedule", "목장모임 및 금요 예배", "1목장: 월요일 저녁 8시 / 2목장: 목요일 저녁 8시 40분\n3목장: 화요일 저녁 8시 / 금요 예배: 금요일 저녁 8시 30분 본당 3층"],
    ["2쪽 아래", "blessing_1", "축복", "새청년 축복"],
  ].map(([group, key, label, def]) => ({ group, key, label, def }));
  const NOTICE_DEFAULTS = [
    "카리스 청년 예배에 오신 여러분을 진심으로 환영합니다. 예배는 신앙의 생명입니다. 예배 3분 전 기도로 준비하시기 바랍니다.",
    "예배의 자리가 축복의 자리입니다. 예배하는 자를 찾으시는 하나님 앞에 공적 예배(새벽, 수요, 주일, 주일 오후)에 참여하셔서 큰 은혜를 체험하시기 바랍니다.",
    "매주 금요일 11시에 청년부 전도를 진행하고 있습니다. 많은 참여 부탁드립니다.",
    "성탄발표 준비 안내: 성탄 전야제(12월 24일 저녁 7시)에 청년부 성탄발표가 있습니다. 연습은 12월 7일, 12일, 14일, 19일에 진행됩니다.",
  ];
  const DEFAULTS = Object.fromEntries(TEXT_FIELDS.map(f => [f.key, f.def]));
  NOTICE_DEFAULTS.forEach((v, i) => { DEFAULTS[`notice_${i + 1}`] = v; });
  Object.assign(DEFAULTS, { logoWidth: "279", illustrationWidth: "410", noticeLineHeight: "1.6" });   // 그림 폭(px)·광고 줄간격

  /** 저장된 값, 없으면 기본값 */
  const textValue = (values, key) => (key in values ? values[key] : DEFAULTS[key] ?? "");
  const NOTICE_MAX = 200;   // 설정 시트에 notice_9999999999 가 있어도 목록을 그만큼 만들지 않는다
  const noticeCount = values => Math.max(NOTICE_DEFAULTS.length, ...Object.keys(values).map(k => +(/^notice_(\d+)$/.exec(k) || [])[1] || 0).filter(n => n <= NOTICE_MAX));
  /** 광고 목록 — 빈 항목은 지운 것으로 본다 */
  const notices = values => Array.from({ length: noticeCount(values) }, (_, i) => textValue(values, `notice_${i + 1}`)).filter(v => v.trim());

  // ── 설정 시트 ──
  const [TEXT_SHEET, PRAYER_SHEET] = S.SETTING_SHEETS;   // 명단 시트 후보에서 빼는 이름과 같은 곳(sheet.js)
  // 그림 키: logo 하나, 일러스트는 여러 장(illustration, illustration2, illustration3 …) — 시트 1열에는 logoImage · illustrationImage(N)
  const imageCell = k => (k === "logo" ? "logoImage" : k.replace(/^illustration/, "illustrationImage"));
  function imageOf(key) {
    if (key === "logoImage") return "logo";
    const m = /^illustrationImage(\d*)$/.exec(key);
    return m ? "illustration" + m[1] : null;
  }
  const illustNo = k => +k.slice(12) || 1;
  const imageLabel = k => (k === "logo" ? "로고 그림" : `일러스트 그림 ${illustNo(k)}`);
  /** 일러스트 키 목록(번호 순) */
  const illustrationKeys = images => Object.keys(images || {}).filter(k => /^illustration\d*$/.test(k)).sort((a, b) => illustNo(a) - illustNo(b));
  /** 새 일러스트에 붙일 다음 키 */
  const nextIllustrationKey = images => { const ks = illustrationKeys(images); const n = ks.length ? illustNo(ks[ks.length - 1]) + 1 : 1; return n === 1 ? "illustration" : "illustration" + n; };

  /** 같은 이름 시트를 비우고 같은 자리에 다시 만든다 */
  function replaceSheet(wb, name) {
    const old = wb.getWorksheet(name);
    const orderNo = old && old.orderNo;
    if (old) wb.removeWorksheet(old.id);
    const ws = wb.addWorksheet(name);
    if (old) ws.orderNo = orderNo;
    return ws;
  }
  const rowsOf = ws => Array.from({ length: ws.rowCount }, (_, i) => ws.getRow(i + 1));
  const text = (row, c) => S.cellText(row.getCell(c).value);

  /** 주보설정 시트 → { values: {키: 값}, images: { logo?: {buffer, extension, imageId} } } */
  function readText(wb) {
    const ws = wb.getWorksheet(TEXT_SHEET), out = { values: {}, images: {} };
    if (!ws) return out;
    const imageRow = {};
    rowsOf(ws).forEach(row => {
      const key = text(row, 1).trim();
      if (!key || key === "키") return;
      const img = imageOf(key);
      if (img) imageRow[row.number] = img; else out.values[key] = text(row, 2);
    });
    ws.getImages().forEach(im => {
      const tl = im.range && im.range.tl;
      const k = tl && imageRow[Math.floor(tl.nativeRow ?? tl.row) + 1];
      const media = wb.getImage(+im.imageId);
      if (k && media) out.images[k] = { buffer: media.buffer, extension: media.extension, imageId: +im.imageId };
    });
    return out;
  }

  /** 주보설정 시트를 다시 쓴다. 사람이 엑셀로 열어도 읽게 1열 키 · 2열 값 · 3열 설명, 그림은 4열 */
  function writeText(wb, { values, images }) {
    const ws = replaceSheet(wb, TEXT_SHEET);
    ws.columns = [{ width: 26 }, { width: 60 }, { width: 22 }, { width: 24 }];
    ws.addRow(["키", "값", "설명"]).font = { bold: true };
    const label = Object.fromEntries(TEXT_FIELDS.map(f => [f.key, `${f.group} · ${f.label}`]));
    const keys = [...TEXT_FIELDS.map(f => f.key), ...Array.from({ length: noticeCount(values) }, (_, i) => `notice_${i + 1}`)];
    Object.keys(values).forEach(k => { if (!keys.includes(k)) keys.push(k); });
    keys.forEach(k => {
      const row = ws.addRow([k, textValue(values, k), label[k] || (/^notice_/.test(k) ? `2쪽 광고 ${k.slice(7)}` : "")]);
      row.getCell(2).alignment = { wrapText: true, vertical: "top" };
    });
    const imgs = images || {}, order = [...(imgs.logo ? ["logo"] : []), ...illustrationKeys(imgs)];
    order.map(k => [k, imgs[k]]).forEach(([k, img]) => {
      const row = ws.addRow([imageCell(k), "그림 (D열)", imageLabel(k)]);
      row.height = 80;
      const id = wb.addImage({ buffer: img.buffer, extension: img.extension });
      ws.addImage(id, { tl: { col: 3, row: row.number - 1 }, ext: { width: 160, height: 100 } });
    });
    dropUnusedMedia(wb);
  }
  /** 어느 시트도 쓰지 않는 그림(뺀 그림·바꾸기 전 그림)을 파일에서 지우고 남은 그림 번호를 다시 매긴다 — 뺀 사진이 파일에 남지 않게 */
  function dropUnusedMedia(wb) {
    const all = wb.worksheets.flatMap(ws => ws._media || []), next = new Map(), media = [];
    all.forEach(m => {
      if (!next.has(m.imageId) && wb.media[m.imageId]) { next.set(m.imageId, media.length); media.push(wb.media[m.imageId]); }
    });
    all.forEach(m => { if (next.has(m.imageId)) m.imageId = next.get(m.imageId); });
    wb.media = media;
  }

  const PRAYER_KIND = { swap: "교체", date: "날짜 문구", name: "이름 고침", offering: "헌금위원", time: "수정 시각" };

  /** 대표기도설정 시트 → 설정 (없으면 빈 설정) */
  function readPrayer(wb) {
    const cfg = emptyPrayerConfig(), ws = wb.getWorksheet(PRAYER_SHEET);
    if (!ws) return cfg;
    const isDate = s => /^\d{4}-\d{2}-\d{2}$/.test(s);   // 날짜 키는 화면 속성·순번 표에 그대로 쓰이므로 이 모양만 받는다
    const iso = s => s.replace(/^(\d{4})-(\d{1,2})-(\d{1,2})$/, (_, y, m, d) => `${y}-${m.padStart(2, "0")}-${d.padStart(2, "0")}`);   // 엑셀에서 2026-9-27 로 적은 것
    rowsOf(ws).forEach(row => {
      const [kind, k0, v0] = [1, 2, 3].map(c => text(row, c).trim());
      const key = iso(k0), val = kind === PRAYER_KIND.swap ? iso(v0) : v0;
      if (kind === PRAYER_KIND.swap && isDate(key) && isDate(val)) cfg.swaps.push({ dateA: key, dateB: val });
      else if (kind === PRAYER_KIND.date && isDate(key)) cfg.dateOverrides[key] = val;
      else if (kind === PRAYER_KIND.name && isDate(key) && val) cfg.nameOverrides[key] = val;
      else if (kind === PRAYER_KIND.offering && parseInt(key, 10) && val) cfg.monthlyOffering[String(parseInt(key, 10))] = val;
      else if (kind === PRAYER_KIND.time) cfg.lastModifiedAt = val;
    });
    return cfg;
  }

  function writePrayer(wb, cfg) {
    const ws = replaceSheet(wb, PRAYER_SHEET);
    ws.columns = [{ width: 14 }, { width: 16 }, { width: 40 }];
    ws.addRow(["종류", "키", "값"]).font = { bold: true };
    cfg.swaps.forEach(s => ws.addRow([PRAYER_KIND.swap, s.dateA, s.dateB]));
    Object.entries(cfg.dateOverrides).forEach(([d, v]) => ws.addRow([PRAYER_KIND.date, d, v]));
    Object.entries(cfg.nameOverrides).forEach(([d, v]) => ws.addRow([PRAYER_KIND.name, d, v]));
    Object.entries(cfg.monthlyOffering).sort((a, b) => a[0] - b[0]).forEach(([m, v]) => ws.addRow([PRAYER_KIND.offering, `${m}월`, v]));
    if (cfg.lastModifiedAt) ws.addRow([PRAYER_KIND.time, "", cfg.lastModifiedAt]);
  }

  /** 두 설정(키 → 값)에서 다른 키 수. get = 키의 값을 읽는 방법 */
  function diffCount(a, b, get = (o, k) => o[k] ?? "") {
    return [...new Set([...Object.keys(a), ...Object.keys(b)])].filter(k => get(a, k) !== get(b, k)).length;
  }
  /** 주보 문구 변경 수 — 화면에 보이는 값(없으면 기본값)으로 비교한다. 기본값을 지우면 1, 기본값과 같은 글을 다시 적으면 0 */
  const textChanges = (orig, now) => diffCount(orig, now, textValue);
  /** 대표기도 설정을 키 → 값으로 펼친다 (바뀐 수 세기용, 수정 시각은 빼고) */
  const flatPrayer = cfg => Object.fromEntries([
    ...cfg.swaps.map((s, i) => [`swap${i}`, `${s.dateA}|${s.dateB}`]),
    ...Object.entries(cfg.dateOverrides).map(([k, v]) => [`date${k}`, v]),
    ...Object.entries(cfg.nameOverrides).map(([k, v]) => [`name${k}`, v]),
    ...Object.entries(cfg.monthlyOffering).map(([k, v]) => [`off${k}`, v]),
  ]);

  const api = {
    sundayOf, weeklyPick, sundaysInMonth, sundaysInYear, dayLabel, birthdayParts, birthdayMd, birthdayYmd, parsePositions, roles, colOf, columns, people,
    teams, weekBirthdays, rotation, schedule, yearView, bulletin, attendance, emptyPrayerConfig,
    TEXT_FIELDS, textValue, notices, noticeCount, readText, writeText, readPrayer, writePrayer,
    diffCount, textChanges, flatPrayer, TEXT_SHEET, PRAYER_SHEET, illustrationKeys, nextIllustrationKey,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.Church = api;
})(this);
