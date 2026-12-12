"use strict";
// 조직도 탭 — 목장 → 셀 카드. 이름표를 끌어 옮기고, 목장·셀을 만들고 이름을 바꾸고, 직분을 고른다.
// 바뀐 값은 명단 표와 같은 행 값(setValue)이라 되돌리기·저장·변경 수를 그대로 탄다. app.js 다음에 불러온다.

const board = $("board");
let boardExtra = [];   // 아직 사람이 없는 새 목장·셀 [목장, 셀 | null]. 사람을 넣지 않으면 저장해도 엑셀에 남지 않는다
let dragId = null;
const ROLE_CLS = { 목자: "r1", 리더: "r2" };
const cmpKo = (a, b) => a.localeCompare(b, "ko", { numeric: true });
const boardCols = () => ({ g: findCol("목장"), c: findCol("셀"), role: findCol("직분") });

function chip(r, k) {
  const role = k.role >= 0 ? r.vals[k.role] : "", st = statusCol >= 0 ? r.vals[statusCol] : "";
  return `<span class="chip${st ? " off" : ""}" draggable="true" data-id="${r.id}" title="끌어서 옮기기 · 눌러서 직분 바꾸기">` +
    (role ? `<span class="role ${ROLE_CLS[role] || "r3"}">${esc(role)}</span>` : "") +
    esc(r.vals[0] || "(이름 없음)") + (st ? `<small>· ${esc(st)}</small>` : "") + "</span>";
}

function renderBoard() {
  const k = boardCols();
  if (k.g < 0 || k.c < 0) { board.innerHTML = `<p class="empty">이 시트에 「목장」·「셀」 칸이 있어야 조직도를 볼 수 있습니다</p>`; return; }
  // 목장·셀 칸은 모든 사람으로 만들고, 쉬는 사람 이름표만 숨긴다
  const shown = r => $("showOff").checked || statusCol < 0 || !r.vals[statusCol];
  const groups = new Map(), none = [];
  const cellOf = (g, c) => {
    if (!groups.has(g)) groups.set(g, new Map());
    const cells = groups.get(g);
    if (c != null && !cells.has(c)) cells.set(c, []);
    return cells.get(c);
  };
  rows.forEach(r => {
    const g = r.vals[k.g], c = r.vals[k.c];
    if (g || c) cellOf(g, c).push(r); else if (shown(r)) none.push(r);
  });
  boardExtra.forEach(([g, c]) => cellOf(g, c));
  const byRole = ps => [...ps.filter(r => k.role >= 0 && r.vals[k.role]), ...ps.filter(r => k.role < 0 || !r.vals[k.role])].filter(shown);

  let html = none.length ? `<section class="nocell drop" data-g="" data-c=""><h2>목장·셀 없음 <span class="n">${none.length}명</span></h2><div class="chips">${none.map(r => chip(r, k)).join("")}</div></section>` : "";
  html += [...groups.keys()].sort(cmpKo).map(g => {
    const cells = groups.get(g), all = [...cells.values()].flat();
    const lead = k.role >= 0 ? all.filter(r => r.vals[k.role] === "목자").map(r => r.vals[0]).join(", ") : "";
    return `<section class="mok"><div class="mokhead">` +
      `<input class="name" data-kind="g" data-g="${esc(g)}" value="${esc(g)}" placeholder="목장 없음" title="눌러서 이름 바꾸기">` +
      `<span class="lead">${lead ? `목자 <b>${esc(lead)}</b>` : "목자 없음"}</span>` +
      `<span class="n">셀 ${cells.size}개 · ${all.length}명</span>` +
      (all.length ? "" : `<button class="x" data-del-g="${esc(g)}" title="빈 목장 지우기">×</button>`) +
      `</div><div class="cells">` +
      [...cells.keys()].sort(cmpKo).map(c => {
        const ps = cells.get(c);
        return `<div class="cellcard drop${ps.length ? "" : " empty"}" data-g="${esc(g)}" data-c="${esc(c)}"><h3>` +
          `<input class="name" data-kind="c" data-g="${esc(g)}" data-c="${esc(c)}" value="${esc(c)}" placeholder="셀 없음" title="눌러서 이름 바꾸기">` +
          `<span class="n">${ps.length}명</span>` +
          (ps.length ? "" : `<button class="x" data-del-c="${esc(c)}" data-g="${esc(g)}" title="빈 셀 지우기">×</button>`) +
          `</h3><div class="chips">${byRole(ps).map(r => chip(r, k)).join("")}</div></div>`;
      }).join("") +
      `<button class="add" data-add-c="${esc(g)}">＋ 셀 만들기</button></div></section>`;
  }).join("");
  board.innerHTML = html + `<button class="add big" data-add-g>＋ 목장 만들기</button>`;
}

// 끌어 옮기기가 안 되는 터치 화면용: 셀 목록에서 골라 옮긴다
function openMove(id, x, y) {
  const k = boardCols(), r = rows.find(r => r.id === id);
  const pairs = new Map();
  [...rows.map(r => [r.vals[k.g], r.vals[k.c]]), ...boardExtra.filter(x => x[1] != null)]
    .filter(([g, c]) => g || c).forEach(([g, c]) => pairs.set(g + "\u0000" + c, [g, c]));
  const items = [...pairs.values()].sort((a, b) => cmpKo(a[0], b[0]) || cmpKo(a[1], b[1]))
    .map(([g, c]) => ({ v: [g, c], label: `${g || "목장 없음"} · ${c || "셀 없음"}`, cur: r.vals[k.g] === g && r.vals[k.c] === c }));
  items.push({ v: ["", ""], label: "목장·셀 없음" });
  openPick(x, y, items, ([g, c]) => {
    const b = [];
    setValue(b, id, k.g, g);
    setValue(b, id, k.c, c);
    record(b);
    boardExtra = boardExtra.filter(([eg, ec]) => !(eg === g && (ec === c || ec == null)));
    render();
  });
}

function uniqueName(base, taken) { let n = base, i = 1; while (taken.includes(n)) n = base + " " + ++i; return n; }
function focusName(sel) { const el = board.querySelector(sel); if (el) { el.focus(); el.select(); } }

// 끌어서 옮기기 — 놓은 카드의 목장·셀을 그 사람에게 쓴다
board.addEventListener("dragstart", e => {
  const c = e.target.closest(".chip");
  if (!c) return;
  dragId = +c.dataset.id;
  c.classList.add("dragging");
  e.dataTransfer.effectAllowed = "move";
  e.dataTransfer.setData("text/plain", "");
});
board.addEventListener("dragend", () => { dragId = null; render(); });
board.addEventListener("dragover", e => {
  const t = e.target.closest(".drop");
  board.querySelectorAll(".over").forEach(o => o !== t && o.classList.remove("over"));
  if (!t || dragId == null) return;
  e.preventDefault();
  t.classList.add("over");
});
board.addEventListener("drop", e => {
  const t = e.target.closest(".drop");
  if (!t || dragId == null) return;
  e.preventDefault();
  const k = boardCols(), b = [];
  setValue(b, dragId, k.g, t.dataset.g);
  setValue(b, dragId, k.c, t.dataset.c);
  record(b);
  boardExtra = boardExtra.filter(([g, c]) => !(g === t.dataset.g && (c === t.dataset.c || c == null)));
  dragId = null;
  render();
});

board.addEventListener("click", e => {
  const k = boardCols();
  const chipEl = e.target.closest(".chip");
  if (chipEl && pickToggled) { pickToggled = false; return; }
  if (chipEl && k.role >= 0) {
    const id = +chipEl.dataset.id, cur = rows.find(r => r.id === id).vals[k.role];
    const setRole = v => { const b = []; setValue(b, id, k.role, v); record(b); render(); };
    const items = optionsOf(k.role).map(v => ({ v, label: v, cur: v === cur }));
    items.push({ v: "", label: "직분 없음", cur: !cur });
    items.push({ label: "＋ 새 직분…", run: () => { const v = prompt("새 직분 이름"); if (v && v.trim()) setRole(v.trim()); } });
    items.push({ label: "다른 셀로 옮기기…", run: () => openMove(id, e.clientX, e.clientY + 4) });
    return openPick(e.clientX, e.clientY + 4, items, setRole, chipEl);
  }
  const b = e.target.closest("button");
  if (!b) return;
  const groupNames = () => [...new Set([...rows.map(r => r.vals[k.g]), ...boardExtra.map(x => x[0])])];
  if (b.dataset.addG != null) {
    const g = uniqueName("새 목장", groupNames());
    boardExtra.push([g, null]);
    render();
    return focusName(`.mokhead .name[data-g="${CSS.escape(g)}"]`);
  }
  if (b.dataset.addC != null) {
    const g = b.dataset.addC;
    const taken = [...rows.filter(r => r.vals[k.g] === g).map(r => r.vals[k.c]), ...boardExtra.filter(x => x[0] === g).map(x => x[1])];
    const c = uniqueName("새 셀", taken);
    boardExtra.push([g, c]);
    render();
    return focusName(`.cellcard .name[data-g="${CSS.escape(g)}"][data-c="${CSS.escape(c)}"]`);
  }
  if (b.dataset.delC != null) boardExtra = boardExtra.filter(([g, c]) => !(g === b.dataset.g && c === b.dataset.delC));
  if (b.dataset.delG != null) boardExtra = boardExtra.filter(([g]) => g !== b.dataset.delG);
  render();
});

// 목장·셀 이름 바꾸기 — 그 목장·셀 사람 모두에게 한 번의 변경으로 쓴다
board.addEventListener("change", e => {
  const i = e.target;
  if (!i.classList.contains("name")) return;
  const k = boardCols(), v = i.value.trim(), { g, c } = i.dataset, b = [];
  if (i.dataset.kind === "g") {
    if (v) {
      rows.filter(r => r.vals[k.g] === g).forEach(r => setValue(b, r.id, k.g, v));
      boardExtra.forEach(x => { if (x[0] === g) x[0] = v; });
    }
  } else if (v) {
    rows.filter(r => r.vals[k.g] === g && r.vals[k.c] === c).forEach(r => setValue(b, r.id, k.c, v));
    boardExtra.forEach(x => { if (x[0] === g && x[1] === c) x[1] = v; });
  }
  record(b);
  render();
});
board.addEventListener("keydown", e => { if (e.key === "Enter" && e.target.classList.contains("name")) e.target.blur(); });
$("showOff").addEventListener("change", render);
