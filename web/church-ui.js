"use strict";
// 주보 · 연락처 및 출석현황 · 대표기도 탭과 ⚙ 설정 패널. 계산은 church.js(Church)가 하고 여기서는 화면만 만든다.
// 명단은 app.js 의 rows 를 그대로 읽으므로, 인원 관리에서 고치면 저장 전에도 다른 탭에 바로 보인다.
// app.js 보다 먼저 불러온다 — app.js 의 전역(rows·headers·esc·toast·changeCount·save)은 함수 안에서만 쓴다.

const byId = id => document.getElementById(id);
let view = "roster";   // app.js 키 처리도 이 값을 본다
let texts = { values: {}, images: {} }, textsOrig = {}, imagesDirty = 0;
let prayerCfg = Church.emptyPrayerConfig(), prayerOrig = {};
const pad2 = n => String(n).padStart(2, "0");
const now = new Date(), todayIso = `${now.getFullYear()}-${pad2(now.getMonth() + 1)}-${pad2(now.getDate())}`;
// 폰(좁은 창)에서는 주보를 반 접은 한 면씩 본다 — 쪽마다 왼쪽 면·오른쪽 면, 모두 4면
const narrow = () => innerWidth <= 720 || innerHeight <= 480;   // 폰을 가로로 눕힌 때도
const vs = { date: Church.sundayOf(todayIso), bPage: 1, bHalf: 0, month: todayIso.slice(0, 7), aPage: 1, year: now.getFullYear(), zoom: {} };
const VIEW_TITLE = { roster: "인원 관리", bulletin: "주보", attendance: "연락처 및 출석현황", prayer: "대표기도" };
const html = s => esc(s).replace(/\n/g, "<br>");
const val = k => Church.textValue(texts.values, k);
const people = () => Church.people(headers, rows.map(r => r.vals));
/** 주보·출석·대표기도 칸이나 설정 패널 입력칸을 고치는 중인가 — 엑셀 다시 불러오기·창 크기·탭 바꾸기·단축키가 모두 이 값을 본다 */
const editingText = () => { const a = document.activeElement; return !!a && (a.isContentEditable || (panel.contains(a) && a.matches("input, textarea"))); };

// ── 엑셀 파일과 주고받기 (app.js 의 열기·저장·변경 수가 부른다) ──
function churchLoad(wb) {
  const prev = Object.values(texts.images);
  texts = Church.readText(wb);
  // 저장·다시 불러오기 뒤에도 같은 그림이면 만들어 둔 data: 주소를 그대로 쓴다(장마다 base64 변환을 다시 하지 않는다)
  Object.values(texts.images).forEach(im => { const same = prev.find(p => p.url && sameBytes(p.buffer, im.buffer)); if (same) im.url = same.url; });
  const urls = new Set(Object.values(texts.images).map(im => im.url));
  imgEls.forEach((c, slot) => { if (!urls.has(c.url)) imgEls.delete(slot); });
  textsOrig = { ...texts.values };
  imagesDirty = 0;
  prayerCfg = Church.readPrayer(wb);
  prayerOrig = Church.flatPrayer(prayerCfg);
  if (!byId("setPanel").hidden) renderPanel();
}
const textChanges = () => Church.textChanges(textsOrig, texts.values) + imagesDirty;
const prayerChanges = () => Church.diffCount(prayerOrig, Church.flatPrayer(prayerCfg));
function churchChanges() { return textChanges() + prayerChanges(); }
/** 바뀐 설정 시트만 다시 쓴다 — 안 바뀐 시트는 파일에 있던 그대로 둔다 */
function churchWrite(wb) {
  if (textChanges()) Church.writeText(wb, texts);
  if (prayerChanges()) Church.writePrayer(wb, { ...prayerCfg, lastModifiedAt: new Date().toISOString() });
}
function changed(rerender = true) {
  if (rerender) renderChurch();
  updateSaveButton();
}

// ── 탭 ──
byId("views").addEventListener("click", e => {
  const b = e.target.closest("[data-view]");
  if (b) setView(b.dataset.view);
});
function setView(v) {
  if (editingText()) document.activeElement.blur();
  view = v;
  byId("views").querySelectorAll("[data-view]").forEach(b => b.classList.toggle("on", b.dataset.view === v));
  Object.keys(VIEW_TITLE).forEach(k => { byId("view-" + k).hidden = k !== v; });
  document.title = VIEW_TITLE[v];
  renderChurch();
  if (!byId("setPanel").hidden) renderPanel();
  fitRoster();
}

// 각 화면이 만든 도구 줄(.vbar)을 위 탭 줄 안 #vslot 으로 옮긴다 — 위 영역을 한 줄 줄인다
function moveBar(sec) {
  const bar = sec.querySelector(".vbar"), slot = byId("vslot");
  slot.replaceChildren(...bar.childNodes);   // .grow 가 확대·인쇄를 오른쪽으로 민다
  bar.remove();
}
function renderChurch() {
  if (view === "roster") byId("vslot").replaceChildren();
  if (!headers || view === "roster") return;
  ({ bulletin: renderBulletin, attendance: renderAttendance, prayer: renderPrayer })[view]();
}

// ── 확대·축소: 처음엔 종이가 창 폭에 들어가게(CSS zoom — 줄인 만큼 폭도 준다). 인쇄할 때는 1 ──
// fill: 주보처럼 종이 폭을 위 줄 양 끝(좌우 24px 안쪽)에 꽉 맞추는 화면 — 100% 보다 커질 수 있다
// opts.cap: 맞춤 배율 상한 · opts.height: 높이도 맞출지(기본 true)
function applyZoom(sec, target, measure, fill, opts = {}) {
  target.style.zoom = 1;
  const m = measure || target;
  let fit = Math.max(20, Math.floor((sec.clientWidth - (fill ? 48 : 16)) / m.offsetWidth * 100));
  // 종이 한 장이 창 안에 다 보이게 — 높이도 맞춘다(폰은 폭만 맞추고 아래로 넘겨 본다)
  if (fill && innerWidth > 720 && opts.height !== false) {
    const room = innerHeight - (m.getBoundingClientRect().top + scrollY) - 40;   // 아래 여백 + 카드 바깥 여백
    fit = Math.max(20, Math.min(fit, Math.floor(room / m.offsetHeight * 100)));
  }
  if (opts.cap) fit = Math.min(fit, opts.cap);
  const z = vs.zoom[view] ?? (fill ? fit : Math.min(100, fit));
  target.style.zoom = z / 100;
  const range = byId("vslot").querySelector("[data-zoom-range]");
  range.min = Math.min(30, fit);
  range.max = Math.max(150, fit);
  range.value = z;
}
// 창 크기를 바꾸면 손으로 정한 확대가 없는 화면은 종이를 다시 맞춘다(글을 고치는 중이면 건너뜀)
let resizeTimer, wasNarrow = narrow();
// 인원 관리 표·조직도는 창 아래 끝까지 — 위 영역 높이가 줄바꿈으로 바뀌어도 맞도록 재서 정한다
function fitRoster() {
  const sec = byId("view-roster");
  for (const el of [byId("gridWrap")]) {   // 조직도는 높이를 묶지 않는다 — 열 끝 버튼이 안쪽 스크롤에 잘리지 않게 페이지가 스크롤된다
    if (sec.hidden || el.hidden || innerWidth <= 720) { el.style.maxHeight = ""; continue; }
    el.style.maxHeight = Math.max(240, innerHeight - (el.getBoundingClientRect().top + scrollY) - 12) + "px";
  }
}
new ResizeObserver(fitRoster).observe(byId("view-roster").querySelector(".head"));
addEventListener("resize", () => {
  fitRoster();
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => {
    if (wasNarrow !== narrow()) { wasNarrow = narrow(); return renderChurch(); }   // 한 면씩 ↔ 펼친 쪽
    if (vs.zoom[view] == null && !editingText()) renderChurch();
  }, 150);
});
function zoomBar() {
  return `<span class="zoom"><button class="btn icon" data-zoom="-10" title="축소" aria-label="축소">−</button>` +
    `<input type="range" data-zoom-range max="150" step="5" aria-label="확대 비율">` +
    `<button class="btn icon" data-zoom="10" title="확대" aria-label="확대">+</button></span>` +
    `<button class="btn" data-print>인쇄</button>`;
}
function pager(page, total) {
  return `<span class="pager"><button class="btn icon" data-step="-1" ${page <= 1 ? "disabled" : ""} aria-label="이전 쪽">‹</button>` +
    `<span class="pg">${page} / ${total}</span>` +
    `<button class="btn icon" data-step="1" ${page >= total ? "disabled" : ""} aria-label="다음 쪽">›</button></span>`;
}
document.addEventListener("click", e => {
  const sec = e.target.closest("#vslot, #view-bulletin, #view-attendance, #view-prayer");
  if (!sec) return;
  if (e.target.closest("[data-print]")) return window.print();
  const z = e.target.closest("[data-zoom]");
  if (z) { vs.zoom[view] = Math.max(20, +byId("vslot").querySelector("[data-zoom-range]").value + +z.dataset.zoom); return renderChurch(); }
  const s = e.target.closest("[data-step]");
  if (s) {
    if (view === "bulletin" && narrow()) {
      const face = Math.min(3, Math.max(0, (vs.bPage - 1) * 2 + vs.bHalf + +s.dataset.step));
      vs.bPage = Math.floor(face / 2) + 1; vs.bHalf = face % 2;
    } else if (view === "bulletin") { vs.bPage += +s.dataset.step; vs.bHalf = 0; }
    else vs.aPage += +s.dataset.step;
    vs.turn = +s.dataset.step;   // 넘기는 방향으로 종이가 밀려 들어온다
    renderChurch();
    if (!byId("setPanel").hidden) renderPanel();   // 설정 패널도 그 쪽 항목으로
    return;
  }
});
// 확대 막대는 배율만 바꾼다 — 화면을 다시 만들지 않는다
const ZOOM_TARGET = { bulletin: ".page-stack", attendance: ".attendance-container", prayer: ".master-sheet" };
document.addEventListener("input", e => {
  if (!e.target.matches("[data-zoom-range]")) return;
  vs.zoom[view] = +e.target.value;
  const t = byId("view-" + view).querySelector(ZOOM_TARGET[view]);
  if (t) t.style.zoom = vs.zoom[view] / 100; else renderChurch();
});
const turnClass = () => { const t = vs.turn; vs.turn = 0; return t > 0 ? " turn-next" : t < 0 ? " turn-prev" : ""; };

// ── 주보 ──
const editable = (k, tag = "span", cls = "") => `<${tag} class="editable-text${cls}" contenteditable="true" data-text-key="${k}">${html(val(k))}</${tag}>`;
const names = (list, sep) => (list.length ? list.map(esc).join(sep) : "-");
const SERVICE = [["찬양", "worship_songs", "worship_team"], ["대표기도", "prayer_topic", null], ["성경 봉독", "scripture_reading", "scripture_reader"],
  ["말씀선포", "sermon_title", "sermon_pastor"], ["헌금", "offering_song", "offering_team"], ["환영 및 광고", "announcement_content", "announcement_leader"],
  ["마침기도", "closing_prayer_content", "closing_prayer_leader"], ["셀 모임", "cell_meeting_content", "cell_meeting_participants"]];

const bytes = b => (b instanceof ArrayBuffer ? new Uint8Array(b) : new Uint8Array(b.buffer, b.byteOffset, b.byteLength));
function sameBytes(a, b) {
  const x = bytes(a), y = bytes(b);
  if (x.length !== y.length) return false;
  for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) return false;
  return true;
}
function imageUrl(k) {
  const im = texts.images[k];
  if (!im) return "";
  if (!im.url) {
    const u = bytes(im.buffer);
    let s = "";
    for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode(...u.subarray(i, i + 0x8000));
    im.url = `data:image/${im.extension};base64,${btoa(s)}`;   // data: — CSP img-src 를 넓히지 않는다
  }
  return im.url;
}
// 그림은 큰 data: 주소라 HTML 글자에 넣지 않는다 — 자리표시(<img data-src="그림 키" data-slot="자리">)를 렌더한 뒤
// 그 자리에 만들어 둔 <img> 를 옮겨 끼운다. 같은 그림이면 다시 해석·디코드하지 않는다
const imgEls = new Map();   // 자리 → { url, el }
function fillImages(root) {
  root.querySelectorAll("img[data-src]").forEach(ph => {
    const url = imageUrl(ph.dataset.src), slot = ph.dataset.slot;
    let c = imgEls.get(slot);
    if (!c || c.url !== url) { c = { url, el: new Image() }; c.el.src = url; imgEls.set(slot, c); }
    [...c.el.attributes].forEach(a => { if (a.name !== "src") c.el.removeAttribute(a.name); });
    [...ph.attributes].forEach(a => { if (a.name !== "data-src" && a.name !== "data-slot") c.el.setAttribute(a.name, a.value); });
    ph.replaceWith(c.el);
  });
}
// 일러스트는 엑셀에 여러 장 넣어 두고 주마다 무작위로 한 장(같은 주는 같은 그림)
function imageSlot(k, cls, label, date) {
  const many = k === "illustration" ? Church.illustrationKeys(texts.images) : [];
  const src = many.length ? Church.weeklyPick(many, date) : k, w = val(k + "Width");
  const tip = many.length > 1 ? `일러스트 ${many.length}장 중 이번 주 그림 · ⚙ 설정에서 더하기·빼기` : "⚙ 설정에서 바꾸기";
  return texts.images[src] ? `<img class="${cls}" data-img="${k}" data-w="${+w || ""}" data-src="${src}" data-slot="b:${k}" alt="${label}" title="${tip}">`
    : `<button class="img-empty" data-img="${k}" data-w="${+w || ""}">${label} 넣기</button>`;
}

function renderBulletin() {
  const sec = byId("view-bulletin"), b = Church.bulletin(people(), vs.date, prayerCfg);
  vs.bPage = Math.min(2, Math.max(1, vs.bPage));
  const half = narrow() ? ` half half-${vs.bHalf}` : "";
  const turn = turnClass(), shown = n => (vs.bPage === n ? ` class="page${half}${turn}"` : ` class="page" hidden`);
  const noticeKeys = Array.from({ length: Church.noticeCount(texts.values) }, (_, i) => `notice_${i + 1}`).filter(k => val(k).trim());
  sec.innerHTML = `<div class="vbar"><input class="field" type="date" id="bDate" value="${b.date}" title="주일 날짜 (다른 요일을 고르면 그 주 주일로)">
      ${narrow() ? pager((vs.bPage - 1) * 2 + vs.bHalf + 1, 4) : pager(vs.bPage, 2)}<span class="grow"></span>${zoomBar()}</div>
    <div class="workspace"><div class="page-stack">
    <div id="page1"${shown(1)}>
      <div class="left">
        <h2 class="section-title">[ 청년부 조직도 ]</h2>
        <div class="org-box">
          <div class="org-header"><div class="org-header-left">♥ 담당목사 : ${editable("headPastor")}</div><div class="org-header-right">♥ 디렉터 : ${editable("director")}</div></div>
          <div class="org-advisor">♥ 고문 : ${editable("advisors")}</div>
          <table class="excel-hover-area" data-goto="org" title="인원 관리 → 조직도에서 고치면 바로 바뀝니다">
            <tr><th>간사</th><th>목자</th><th>셀리더</th><th>인턴</th></tr>
            ${b.teams.map(t => `<tr><td class="excel-edit-target">${esc(t.division)}<br>${names(t.secretaries, "<br>")}</td>` +
              `<td class="excel-edit-target">${names(t.pastors, "<br>")}</td><td>${names(t.leaders, " / ")}</td><td>${names(t.interns, " / ")}</td></tr>`).join("")}
          </table>
          <div class="org-footer">새청년 담당 : ${editable("newYouthLeader")} / 찬양팀 리더 : ${editable("worshipLeader")}</div>
        </div>
        <div class="section"><strong>[ 예배 안내 ]</strong><br>${editable("worshipInfo1")}<br>${editable("worshipInfo2")}</div>
        <div class="section"><strong>[ 오시는 길 ]</strong><br>${editable("wayToChurch1")}<br>${editable("wayToChurch2")}</div>
        <div class="section"><strong>[ 연락처 ]</strong><br>${editable("contact1")}<br>${editable("contact2")}</div>
      </div>
      <div class="right">
        <div class="slogan"><span>${esc(b.year)}</span> ${editable("sloganLabel")}</div>
        ${editable("sloganTitle", "div", " title")}
        <div class="logo-container">${imageSlot("logo", "main-logo", "로고")}</div>
        <div class="illustration">${imageSlot("illustration", "", "일러스트", b.date)}</div>
        <div class="date">${esc(b.date)}</div>
      </div>
    </div>
    <div id="page2"${shown(2)}>
      <div class="left">
        <h2 class="section-title">[ 예배 순서 ]</h2>
        <table class="service-table">${SERVICE.map(([label, a, c]) => `<tr><th>${label}</th><td>${editable(a)}</td><td>` +
          (c ? editable(c) : `<span data-goto="prayer" title="대표기도 탭에서 바꿉니다">${esc(b.prayerLeader)}</span>`) + `</td></tr>`).join("")}</table>
        <div class="section service-subsection">
          <h3 class="section-subtitle">[ 대표기도 헌금위원 ]</h3>
          <table class="offering-table" data-goto="prayer" title="대표기도 탭에서 바꿉니다">
            <tr><th colspan="2">날짜</th><th>대표기도</th><th>헌금위원</th></tr>
            ${b.offeringDates.map((d, i) => `<tr>` +
              (i ? "" : `<td rowspan="${b.offeringDates.length}" class="month-cell">${esc(b.offeringMonth)}</td>`) +
              `<td>${esc(d)}</td><td>${esc(b.monthlyPrayers[i] || "-")}</td>` +
              (i ? "" : `<td rowspan="${b.offeringDates.length}" class="offering-member-cell">${esc(b.offeringText)}</td>`) + `</tr>`).join("")}
          </table>
        </div>
      </div>
      <div class="right">
        <h2 class="section-title">[ 광고 ]</h2>
        <ol class="notice-list" id="noticeList">${noticeKeys.map(k => `<li>${editable(k)}</li>`).join("")}</ol>
        <div class="bottom-section-wrapper">
          <div class="section offering-section"><div class="offering-content">
            <p><strong class="offering-label">** 청년부 회비 계좌 안내 (회비 매월 5천원)</strong><br>${editable("offering_account")}</p>
            <p><strong class="offering-label">** 청년부 목장모임 및 금요 예배</strong><br>${editable("cell_meeting_schedule")}</p>
          </div></div>
          <div class="section blessing-section">
            <h3 class="section-subtitle">[ 축복 ]</h3>
            <div class="blessing-box"><ul>
              <li>${editable("blessing_1")}</li>
              <li><span class="blessing-text">생일자 축복</span>${b.birthdays.length ? `<span class="birthday-names"> ${b.birthdays.map(esc).join(", ")}</span>` : ""}</li>
            </ul></div>
          </div>
        </div>
      </div>
    </div>
    </div></div>`;
  moveBar(sec);
  fillImages(sec);
  // CSP(style-src 'self')가 style 속성을 막으므로 크기는 렌더 뒤 CSSOM 으로 넣는다
  sec.querySelectorAll("[data-w]").forEach(el => { if (el.dataset.w) el.style.width = el.dataset.w + "px"; });
  byId("noticeList").style.setProperty("--notice-line-height", +val("noticeLineHeight") || 1.6);
  applyZoom(sec, sec.querySelector(ZOOM_TARGET.bulletin), sec.querySelector(`#page${vs.bPage}`), true);
}
/** 패널에서 고친 값 하나만 주보에 반영한다(주보 전체를 다시 만들지 않는다). 그 자리가 없거나 목록이 바뀌면 false — 다시 만든다 */
function showText(k) {
  const sec = byId("view-bulletin");
  if (view !== "bulletin" || !sec.querySelector(".page-stack")) return false;
  if (k === "noticeLineHeight") { byId("noticeList").style.setProperty("--notice-line-height", +val(k) || 1.6); return true; }
  const w = /^(.+)Width$/.exec(k);
  if (w) { const px = +val(k); sec.querySelectorAll(`[data-img="${w[1]}"]`).forEach(el => { el.style.width = px ? px + "px" : ""; }); return true; }
  const els = sec.querySelectorAll(`[data-text-key="${k}"]`);
  if (!els.length || (k.startsWith("notice_") && !val(k).trim())) return false;   // 비운 광고는 목록에서 빠진다
  els.forEach(el => { el.innerHTML = html(val(k)); });
  return true;
}

// 주보 글자 바로 고치기: Enter 는 마침, Shift+Enter 는 줄바꿈, Esc 는 취소
const bView = byId("view-bulletin");
bView.addEventListener("keydown", e => {
  const el = e.target.closest("[data-text-key]");
  if (!el) return;
  if (e.key === "Enter" && !e.shiftKey && !e.isComposing) { e.preventDefault(); el.blur(); }
  if (e.key === "Escape") { el.innerHTML = html(val(el.dataset.textKey)); el.blur(); }
});
bView.addEventListener("paste", e => {
  if (!e.target.closest("[data-text-key]")) return;
  e.preventDefault();   // 서식 없이 글자만 붙인다
  document.execCommand("insertText", false, e.clipboardData.getData("text/plain"));
});
bView.addEventListener("focusout", e => {
  const el = e.target.closest("[data-text-key]");
  if (!el) return;
  const k = el.dataset.textKey, v = el.innerText.replace(/ /g, " ").replace(/\n+$/, "").trim();
  if (v === val(k)) return;
  texts.values[k] = v;
  if (k.startsWith("notice_") && !v) changed(); else changed(false);   // 비운 광고는 목록에서 뺀다
});
document.addEventListener("change", e => {
  if (e.target.id !== "bDate" || !e.target.value) return;
  vs.date = Church.sundayOf(e.target.value);
  renderBulletin();
});
bView.addEventListener("click", e => {
  if (e.target.closest("[data-img]")) return openPanel();
  const g = e.target.closest("[data-goto]");
  if (!g) return;
  if (g.dataset.goto === "org") { setView("roster"); document.querySelector('#tabs [data-tab="org"]').click(); } else setView("prayer");
});

// ── 연락처 및 출석현황: 셀마다 A4 세로 표, 한 쪽에 셀 3개 ──
const PER_PAGE = 3, MIN_ROWS = 8;
function renderAttendance() {
  const sec = byId("view-attendance"), [y, m] = vs.month.split("-").map(Number);
  const groups = Church.attendance(people(), y, m), total = Math.max(1, Math.ceil(groups.length / PER_PAGE));
  vs.aPage = Math.min(total, Math.max(1, vs.aPage));
  const turn = turnClass();
  const cols = `<colgroup><col class="col-no"><col class="col-name"><col class="col-birth"><col class="col-phone"><col class="col-action"><col class="col-training">${'<col class="col-week">'.repeat(5)}</colgroup>`;
  const body = groups.map((g, i) => {
    const on = Math.floor(i / PER_PAGE) + 1 === vs.aPage;
    // 빈 줄: 이름 칸에 이름을 적으면 이 셀에 새 사람으로 들어간다. 늘 빈 줄 하나는 남긴다
    const blank = Array.from({ length: Math.max(1, MIN_ROWS - g.members.length) }, (_, j) => `<tr class="att-blank${g.members.length + j >= MIN_ROWS ? " att-extra" : ""}" data-cell="${esc(g.cellName)}"><td>${g.members.length + j + 1}</td><td class="att-edit att-new" data-f="이름"></td>${"<td></td>".repeat(9)}</tr>`).join("");
    return `<div class="cell-groups${on ? turn : ""}"${on ? "" : " hidden"}><table class="attendance-table">${cols}<thead>` +
      `<tr><th class="table-title" colspan="11">${esc(g.cellName.endsWith("셀") ? g.cellName : g.cellName + "셀")} 연락처 및 출석현황</th></tr>` +
      `<tr><th rowspan="2"></th><th rowspan="2">이름</th><th rowspan="2">생일</th><th rowspan="2">연락처</th><th rowspan="2">행삶</th><th rowspan="2">양육</th><th colspan="5">${esc(g.attendanceMonth)}</th></tr>` +
      `<tr>${[0, 1, 2, 3, 4].map(n => `<th>${esc(g.sundayDates[n] || "")}</th>`).join("")}</tr></thead><tbody>` +
      g.members.map((p, n) => `<tr data-ri="${p.ri}"><td>${n + 1}</td>` +
        `<td class="att-edit" data-f="이름">${esc(p.name)}</td><td class="att-edit" data-f="생일">${esc(p.birthday)}</td><td class="att-edit" data-f="연락처">${esc(p.phone)}</td>` +
        `<td class="att-edit" data-f="행삶">${p.action}</td><td class="att-edit" data-f="양육">${p.training}</td>${"<td></td>".repeat(5)}</tr>`).join("") +
      blank + `</tbody></table></div>`;
  }).join("");
  sec.innerHTML = `<div class="vbar"><input class="field" type="month" id="aMonth" value="${vs.month}" title="달">${pager(vs.aPage, total)}` +
    `<span class="grow"></span>${zoomBar()}</div>` +
    `<div class="attendance-container">${body || `<p class="paper-empty">이 시트에 「셀」 칸이 있고 상태가 빈 사람이 있어야 출석표가 만들어집니다</p>`}</div>`;
  moveBar(sec);
  applyZoom(sec, sec.querySelector(ZOOM_TARGET.attendance), null, true);
}
// 출석표 칸을 눌러 고친다 — 값은 명단의 그 사람 행에 쓴다(되돌리기·저장·변경 수를 그대로 탄다)
const ATT_COL = { 이름: "name", 생일: "birthday", 연락처: "phone", 행삶: "action", 양육: "training" };
const attCol = f => Church.columns(headers)[ATT_COL[f]];   // 출석표를 만든 Church.people 과 같은 열
byId("view-attendance").addEventListener("click", e => {
  const td = e.target.closest("td.att-edit");
  if (!td || td.querySelector("[contenteditable]")) return;
  if (td.classList.contains("att-new")) return editCell(td, v => addToCell(td.parentElement.dataset.cell, v));
  const row = rows[+td.parentElement.dataset.ri], c = attCol(td.dataset.f);
  if (!row || c < 0) return;
  const put = v => { const b = []; setValue(b, row.id, c, v); record(b); render(); };
  if (td.dataset.f === "행삶" || td.dataset.f === "양육") {
    const cur = row.vals[c] || "";
    return openPick(e.clientX, e.clientY + 4, [{ v: "◯", label: "◯ 마침", cur: cur === "◯" }, { v: "△", label: "△ 하는 중", cur: cur === "△" }, { v: "", label: "비우기", cur: !cur }], put, td);
  }
  // 생일 칸은 화면에 월/일만 보이지만, 고칠 때는 명단의 원래 값(연도 포함)으로 연다
  editCell(td, v => put(v), td.dataset.f === "생일" ? row.vals[c] || "" : undefined);
});
/** 출석표 빈 줄에 적은 이름을 그 셀(같은 목장)의 새 사람으로 명단에 넣는다 — 그 셀 마지막 사람 바로 아래. 되돌리기 한 번에 빠진다 */
function addToCell(cell, name) {
  const { name: nc, cell: cc, group: gc } = Church.columns(headers);   // 출석표를 만든 Church.people 과 같은 열
  if (!name || nc < 0 || cc < 0) return;
  const same = rows.filter(r => (r.vals[cc] || "").trim() === cell), last = same[same.length - 1];
  const r = { id: nextId++, src: null, orig: headers.map(() => ""), vals: headers.map(() => ""), added: true };
  r.vals[nc] = name;
  r.vals[cc] = last ? last.vals[cc] : cell;   // 같은 셀 사람의 원래 글자 그대로(끝 공백까지) — 조직도 카드가 갈리지 않게
  if (gc >= 0 && last) r.vals[gc] = last.vals[gc];
  const index = last ? rows.indexOf(last) + 1 : rows.length;
  rows.splice(index, 0, r);
  record([{ type: "add", row: r, index }]);
  render();
}
document.addEventListener("change", e => {
  if (e.target.id !== "aMonth" || !e.target.value) return;
  vs.month = e.target.value;
  vs.aPage = 1;
  renderAttendance();
});

// ── 대표기도: 연간 표(좌 1~6월 · 우 7~12월), 끌어 놓아 바꾸기, 눌러서 이름 고치기 ──
function renderPrayer() {
  const sec = byId("view-prayer"), sched = Church.schedule(people(), vs.year, prayerCfg), yv = Church.yearView(sched, prayerCfg);
  const pane = months => `<div class="master-pane"><table class="master-table"><thead><tr><th colspan="2">날짜</th><th>대표기도</th><th>헌금위원</th></tr></thead><tbody>` +
    months.map(m => m.days.map((d, i) => `<tr>` +
      (i ? "" : `<td class="cell-month" rowspan="${m.days.length}">${m.monthLabel}</td>`) +
      `<td class="cell-day">${d.dayLabel}</td>` +
      `<td class="cell-prayer${d.changed ? " is-swapped" : ""}" draggable="true" data-date="${d.iso}" data-label="${esc(d.fullLabel)}"${d.changed ? ` title="원래 순번: ${esc(d.base)}"` : ""}>${esc(d.prayer)}</td>` +
      (i ? "" : `<td class="cell-offering" rowspan="${m.days.length}" data-month="${m.month}">${esc(m.offeringText)}</td>`) + `</tr>`).join("")).join("") +
    `</tbody></table></div>`;
  sec.innerHTML = `<div class="vbar"><label class="yr">연도 <input class="field" type="number" id="pYear" min="2020" max="2040" value="${vs.year}"></label>` +
    `<span class="grow"></span>${zoomBar()}</div>` +
    `<div class="workspace workspace-wide"><div class="content-main"><div class="master-sheet">` +
    `<div class="master-title-bar"><div class="master-title-spacer" aria-hidden="true"></div><h1 class="master-title">${vs.year} 카리스 청년부 대표기도 및 헌금위원 명단</h1><p class="master-updated">${esc(yv.caption)}</p></div>` +
    `<div class="year-master-grid">${pane(yv.left)}${pane(yv.right)}</div></div></div>` +
    `</div>`;
  moveBar(sec);
  // 1년 표 전체가 한 화면에 — 표가 저절로 넓어지므로 100% 위로는 키우지 않고, 한 줄로 쌓이는 좁은 창(960 이하)은 높이를 맞추지 않는다
  applyZoom(sec, sec.querySelector(ZOOM_TARGET.prayer), null, true, { cap: 100, height: innerWidth > 960 });
}

/** 그 주일 담당을 v 로. 이름 고침을 빼고 계산한 값과 같거나 비우면 고침을 지운다 */
function setPrayer(date, v) {
  const nameOverrides = { ...prayerCfg.nameOverrides };
  delete nameOverrides[date];
  const plain = Church.schedule(people(), vs.year, { ...prayerCfg, nameOverrides }).find(r => r.iso === date).resolved;
  if (v && v !== plain) nameOverrides[date] = v;
  prayerCfg = { ...prayerCfg, nameOverrides };
}
function editCell(td, done, start) {
  if (td.querySelector("[contenteditable]")) return;
  const shown = start ?? td.textContent.trim(), orig = /^[—-]?$/.test(shown) ? "" : shown, sp = document.createElement("span");   // 「—」(빈 칸)은 비운 채로 시작
  sp.className = "prayer-edit-input";
  sp.contentEditable = "true";
  sp.textContent = orig;
  td.draggable = false;
  td.replaceChildren(sp);
  let off = false;
  const finish = ok => {
    if (off) return;
    off = true;
    const v = sp.textContent.trim();
    if (ok && v !== orig) { done(v); changed(); } else renderChurch();
  };
  sp.addEventListener("keydown", e => {
    if (e.key === "Enter" && !e.isComposing) { e.preventDefault(); finish(true); }
    if (e.key === "Escape") finish(false);
  });
  sp.addEventListener("blur", () => finish(true));
  sp.focus();
  getSelection().selectAllChildren(sp);
}
const pView = byId("view-prayer");
let prayerDrag = null;
pView.addEventListener("click", e => {
  const p = e.target.closest(".cell-prayer[data-date]");
  if (p) return editCell(p, v => setPrayer(p.dataset.date, v));
  const o = e.target.closest(".cell-offering[data-month]");
  if (o) editCell(o, v => {
    const monthlyOffering = { ...prayerCfg.monthlyOffering };
    if (v && v !== "—") monthlyOffering[o.dataset.month] = v; else delete monthlyOffering[o.dataset.month];
    prayerCfg = { ...prayerCfg, monthlyOffering };
  });
});
pView.addEventListener("dragstart", e => {
  const c = e.target.closest(".cell-prayer[data-date]");
  if (!c) return;
  prayerDrag = { date: c.dataset.date, name: c.textContent.trim() };
  c.classList.add("is-dragging");
  e.dataTransfer.effectAllowed = "move";
  e.dataTransfer.setData("text/plain", "");
});
pView.addEventListener("dragover", e => {
  const c = e.target.closest(".cell-prayer[data-date]");
  pView.querySelectorAll(".drag-over").forEach(x => x !== c && x.classList.remove("drag-over"));
  if (!c || !prayerDrag || c.dataset.date === prayerDrag.date) return;
  e.preventDefault();
  c.classList.add("drag-over");
});
pView.addEventListener("dragend", () => { prayerDrag = null; pView.querySelectorAll(".is-dragging, .drag-over").forEach(x => x.classList.remove("is-dragging", "drag-over")); });
pView.addEventListener("drop", e => {
  const c = e.target.closest(".cell-prayer[data-date]");
  if (!c || !prayerDrag || c.dataset.date === prayerDrag.date) return;
  e.preventDefault();
  const src = prayerDrag, tgt = { date: c.dataset.date, name: c.textContent.trim() };
  prayerDrag = null;
  setPrayer(src.date, tgt.name);   // 원래 화면과 같이 두 주일에 이름을 맞바꿔 적는다
  setPrayer(tgt.date, src.name);
  changed();
  toast(`${src.name} ↔ ${tgt.name}`);
});
document.addEventListener("change", e => {
  if (e.target.id !== "pYear" || !(+e.target.value >= 2000 && +e.target.value <= 2100)) return;
  vs.year = +e.target.value;
  renderPrayer();
});

// ── ⚙ 설정 패널: 지금 탭에서 고칠 수 있는 것. 고치면 바로 화면에 보이고 「저장」 수에 들어간다 ──
byId("setBtn").addEventListener("click", () => (byId("setPanel").hidden ? openPanel() : closePanel()));
byId("setClose").addEventListener("click", closePanel);
function openPanel() { togglePanel(true); renderPanel(); renderChurch(); }
function closePanel() { togglePanel(false); renderChurch(); }   // 다시 맞춘 폭으로 종이 크기를 다시 잰다
function togglePanel(open) {
  byId("setPanel").hidden = !open;
  byId("setBtn").setAttribute("aria-expanded", String(open));
  document.body.classList.toggle("panel-open", open);   // 넓은 창에서는 본문이 패널 폭만큼 비켜서 저장 버튼이 가려지지 않는다
}

const field = (k, label) => `<label class="sf"><span>${esc(label)}</span><textarea class="field" rows="${val(k).includes("\n") ? 3 : 1}" data-k="${k}">${esc(val(k))}</textarea></label>`;
function renderPanel() {
  const body = byId("setBody");
  byId("setTitle").textContent = `${VIEW_TITLE[view]} 설정`;
  if (view === "bulletin") {
    // 지금 보는 쪽(‹ 1/2 ›)의 항목만 보인다 — 「1쪽 …」·「2쪽 …」 그룹, 그림은 1쪽, 광고는 2쪽
    const pg = vs.bPage, onPage = g => !/^[12]쪽/.test(g) || g.startsWith(pg + "쪽");
    const groups = [...new Set(Church.TEXT_FIELDS.map(f => f.group))].filter(onPage);
    const notices = Array.from({ length: Church.noticeCount(texts.values) }, (_, i) => `notice_${i + 1}`).filter(k => val(k).trim());
    const img = (k, label, max) => `<div class="sf"><span>${label}</span><div class="imgrow">` +
      `<label class="btn">그림 고르기<input type="file" accept="image/png,image/jpeg,image/gif" data-upload="${k}" hidden></label>` +
      (texts.images[k] ? `<button class="btn danger" data-unimg="${k}">빼기</button>` : "") + `</div>` +
      `<input type="range" min="50" max="${max}" data-k="${k}Width" value="${+val(k + "Width")}" aria-label="${label} 폭"> <small>${+val(k + "Width")}px</small></div>`;
    const ks = Church.illustrationKeys(texts.images);
    const illusts = () => `<div class="sf"><span>일러스트 ${ks.length}장 — 주마다 무작위로 한 장 (같은 주는 같은 그림)</span>` +
      (ks.length ? `<div class="thumbs">${ks.map(k => `<figure><img data-src="${k}" data-slot="t:${k}" alt="일러스트"><button class="btn icon danger" data-unimg="${k}" title="이 그림 빼기" aria-label="이 그림 빼기">×</button></figure>`).join("")}</div>` : "") +
      `<div class="imgrow"><label class="btn">＋ 그림 더하기<input type="file" accept="image/png,image/jpeg,image/gif" data-upload-many="illustration" multiple hidden></label></div>` +
      `<input type="range" min="50" max="500" data-k="illustrationWidth" value="${+val("illustrationWidth")}" aria-label="일러스트 폭"> <small>${+val("illustrationWidth")}px</small></div>`;
    body.innerHTML = `<p class="note">${pg}쪽 항목입니다. 위 ‹ › 로 쪽을 넘기면 그 쪽 항목이 보입니다.</p>` + groups.map(g => `<h4>${g}</h4>` + Church.TEXT_FIELDS.filter(f => f.group === g).map(f => field(f.key, f.label)).join("")).join("") +
      (pg === 2 ? `<h4>2쪽 광고</h4>` + notices.map((k, i) => `<div class="sfrow">${field(k, `${i + 1}`)}<button class="btn icon" data-unnotice="${k}" title="이 광고 빼기" aria-label="이 광고 빼기">×</button></div>`).join("") +
      `<button class="btn" data-addnotice>＋ 광고 추가</button>` +
      `<label class="sf"><span>광고 줄간격</span><input type="range" min="1.1" max="1.8" step="0.05" data-k="noticeLineHeight" value="${+val("noticeLineHeight")}"> <small>${+val("noticeLineHeight") || 1.6}</small></label>` : "") +
      (pg === 1 ? `<h4>1쪽 그림</h4>${img("logo", "로고", 500)}${illusts()}` : "") +
      `<p class="note">문구와 그림은 명단 엑셀의 「${Church.TEXT_SHEET}」 시트에 저장됩니다. 조직도 표는 인원 관리의 목장·직분으로 만들어집니다.</p>`;
    fillImages(body);
  } else if (view === "prayer") {
    const dates = Object.entries(prayerCfg.dateOverrides).sort();
    const names = Object.entries(prayerCfg.nameOverrides).sort();
    body.innerHTML = `<h4>사용 안내</h4><ul class="side-guide-list"><li><strong>🔀 끌어 놓기</strong>대표기도 칸을 다른 주일로 끌어 놓으면 두 주일이 바뀝니다.</li><li><strong>✏️ 이름 고치기</strong>대표기도 · 헌금위원 칸을 누르면 바로 고칩니다. 비우면 원래 순번으로 돌아갑니다.</li><li><strong>📝 날짜 문구·바꾼 기록</strong>추석 같은 날짜 문구와 바꾼 기록은 이 패널 아래에서 고칩니다.</li></ul><p class="side-guide-order"><strong>기본 순서 기준</strong>직분: 간사 → 목자 → 리더 → 인턴<br>같은 직분 내: 1목장 → 2목장 → 3목장<br>같은 목장 내: 가나다순</p>` +
      `<h4>월별 헌금위원 (${vs.year}년 표와 같음)</h4>` +
      Array.from({ length: 12 }, (_, i) => `<label class="sf inline"><span>${i + 1}월</span><input class="field" data-off="${i + 1}" value="${esc(prayerCfg.monthlyOffering[i + 1] || "")}" placeholder="—"></label>`).join("") +
      `<h4>날짜 문구 (순번 대신 적을 말 — 추석·연합 예배 등)</h4>` +
      dates.map(([d, v]) => `<div class="sfrow"><input class="field" type="date" value="${esc(d)}" disabled><input class="field" data-dov="${esc(d)}" value="${esc(v)}"><button class="btn icon" data-undov="${esc(d)}" aria-label="빼기">×</button></div>`).join("") +
      `<div class="sfrow"><input class="field" type="date" id="newDovDate"><input class="field" id="newDovText" placeholder="예: 추석 연합 예배"><button class="btn" data-adddov>추가</button></div>` +
      `<h4>바꾼 담당 ${names.length}건</h4>` +
      (names.length ? names.map(([d, v]) => `<div class="sfrow"><span class="grow">${esc(Church.dayLabel(d))} · ${esc(v)}</span><button class="btn" data-unname="${esc(d)}">원래대로</button></div>`).join("") +
        `<button class="btn danger" data-unnames>모두 원래 순번으로</button>` : `<p class="note">표에서 끌어 놓거나 이름을 고치면 여기에 쌓입니다.</p>`) +
      `<p class="note">대표기도 설정은 명단 엑셀의 「${Church.PRAYER_SHEET}」 시트에 저장됩니다.</p>`;
  } else {
    body.innerHTML = `<p class="note">${view === "attendance" ? "출석표는 인원 관리의 셀·직분·연락처·행삶·양육과 상태로 바로 만들어집니다. 따로 고칠 문구가 없습니다." : "명단은 표에서 바로 고칩니다. 주보 문구·대표기도는 해당 탭에서 이 설정을 열어 고칩니다."}</p>`;
  }
}
const panel = byId("setPanel");
panel.addEventListener("input", e => {
  const t = e.target;
  if (t.dataset.k) {
    texts.values[t.dataset.k] = t.value;
    if (t.type === "range") t.nextElementSibling.textContent = t.dataset.k === "noticeLineHeight" ? t.value : `${t.value}px`;
    return changed(!showText(t.dataset.k));
  }
  if (t.dataset.off) {
    const monthlyOffering = { ...prayerCfg.monthlyOffering };
    if (t.value.trim()) monthlyOffering[t.dataset.off] = t.value.trim(); else delete monthlyOffering[t.dataset.off];
    prayerCfg = { ...prayerCfg, monthlyOffering };
    return changed();
  }
  if (t.dataset.dov) {
    prayerCfg = { ...prayerCfg, dateOverrides: { ...prayerCfg.dateOverrides, [t.dataset.dov]: t.value } };
    changed();
  }
});
panel.addEventListener("click", e => {
  const b = e.target.closest("button");
  if (!b) return;
  const d = b.dataset;
  if (d.addnotice != null) texts.values[`notice_${Church.noticeCount(texts.values) + 1}`] = "새 광고";
  else if (d.unnotice) texts.values[d.unnotice] = "";
  else if (d.unimg) { delete texts.images[d.unimg]; imagesDirty++; }
  else if (d.undov) { const x = { ...prayerCfg.dateOverrides }; delete x[d.undov]; prayerCfg = { ...prayerCfg, dateOverrides: x }; }
  else if (d.adddov != null) {
    const date = byId("newDovDate").value, text = byId("newDovText").value.trim();
    if (!date || !text) return toast("날짜와 문구를 모두 넣어 주세요", true);
    if (new Date(date + "T00:00:00Z").getUTCDay() !== 0) return toast("주일(일요일) 날짜를 골라 주세요", true);
    prayerCfg = { ...prayerCfg, dateOverrides: { ...prayerCfg.dateOverrides, [date]: text } };
  } else if (d.unname) { const x = { ...prayerCfg.nameOverrides }; delete x[d.unname]; prayerCfg = { ...prayerCfg, nameOverrides: x }; }
  else if (d.unnames != null) prayerCfg = { ...prayerCfg, nameOverrides: {}, swaps: [] };
  else return;
  changed();
  renderPanel();
});
const IMAGE_TYPES = { "image/png": "png", "image/jpeg": "jpeg", "image/gif": "gif" };
panel.addEventListener("change", async e => {
  const one = e.target.dataset.upload, many = e.target.dataset.uploadMany != null;
  const files = [...(e.target.files || [])].slice(0, one ? 1 : undefined);
  if (!(one || many) || !files.length) return;
  const bad = files.find(f => !IMAGE_TYPES[f.type] || f.size > 5 * 1024 * 1024);
  if (bad) return toast(IMAGE_TYPES[bad.type] ? `그림이 너무 큽니다 (5MB 까지): ${bad.name}` : `PNG·JPG·GIF 그림만 넣을 수 있습니다: ${bad.name}`, true);
  for (const f of files) {
    const k = one || Church.nextIllustrationKey(texts.images), old = texts.images[k];
    texts.images[k] = { buffer: new Uint8Array(await f.arrayBuffer()), extension: IMAGE_TYPES[f.type], imageId: old && old.imageId };
    imagesDirty++;
  }
  changed();
  renderPanel();
});
// 패널을 닫은 Esc 는 여기서 끝낸다 — 뒤에 등록된 app.js 가 명단 체크까지 풀지 않게. 고르기 창·메뉴가 떠 있으면 그것부터 닫는다(app.js)
document.addEventListener("keydown", e => {
  if (e.key === "Escape" && !panel.hidden && !e.target.isContentEditable && pickEl.hidden && menu.hidden) { closePanel(); e.stopImmediatePropagation(); }
});
