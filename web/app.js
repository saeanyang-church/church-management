"use strict";
// 인원 관리 — 브라우저가 컴퓨터의 엑셀 파일을 직접 열고 쓴다. 명단은 이 페이지 밖으로 나가지 않는다.

const $ = id => document.getElementById(id);
const grid = $("grid");
const menu = $("menu");
const esc = s => String(s).replace(/[&<>"]/g, ch => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch]));
const PLUS = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg>';
const FILTERS = ["목장", "셀", "상태"];
const SYNC_OK = "엑셀과 같음";
const ACTIVE = "\u0000active";   // 상태 필터 「출석자」 — 출석 화면처럼 상태가 빈칸인 사람

// ── 열린 파일 ──
let fileHandle = null, loadedBytes = null, loadedVersion = "", sheetName = null, fileMissing = false, saving = false;
// ── 표 ──
let headers = [], rows = [], nextId = 1, deleted = 0;
const undoStack = [], redoStack = [];   // 항목 하나 = 한 번에 한 일(여러 칸일 수 있음)
const picked = new Set();               // 번호 칸으로 체크한 행 id
let filterEls = [], statusCol = -1;
let sort = { col: -1, dir: 1 }, sel = null, editing = null, lastPick = null, menuRow = null;

const versionOf = file => `${file.lastModified}-${file.size}`;
// 폰 브라우저처럼 파일에 바로 쓰지 못하는 곳: 골라서 열고, 저장하면 고친 파일을 내려받는다
const canWrite = "showOpenFilePicker" in window;
const fileOnly = file => ({ name: file.name, getFile: async () => file });
const findCol = name => Church.colOf(headers, name);   // 열 고르기 규칙은 church.js 한 곳(주보·출석표와 같은 열)
const nameOf = r => r.vals[Math.max(findCol("이름"), 0)];   // 「이름」 칸이 없으면 첫 칸

// ── 이 브라우저 안 저장소: 파일 위치(handle)와 저장 전 백업 ──
const idb = (() => {
  let dbp;
  const open = () => dbp ??= new Promise((res, rej) => {
    const r = indexedDB.open("roster", 1);
    r.onupgradeneeded = () => { r.result.createObjectStore("kv"); r.result.createObjectStore("backups", { autoIncrement: true }); };
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
  const run = async (store, mode, fn) => {
    const db = await open();
    return new Promise((res, rej) => {
      const tx = db.transaction(store, mode);
      const req = fn(tx.objectStore(store));
      tx.oncomplete = () => res(req && req.result);
      tx.onerror = () => rej(tx.error);
    });
  };
  return {
    close: async () => { if (dbp) (await dbp).close(); dbp = null; },
    get: k => run("kv", "readonly", s => s.get(k)),
    set: (k, v) => run("kv", "readwrite", s => s.put(v, k)),
    backups: () => run("backups", "readonly", s => s.getAll()),
    async addBackup(b) {
      await run("backups", "readwrite", s => s.add(b));
      await run("backups", "readwrite", s => {
        const keys = s.getAllKeys();
        keys.onsuccess = () => keys.result.slice(0, -5).forEach(k => s.delete(k));
        return keys;
      });
    },
  };
})();

// ── 파일 열기 ──
async function openHandle(handle) {
  const file = await handle.getFile();
  const bytes = await file.arrayBuffer();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes);
  const { names, defaultName } = RosterSheet.rosterSheets(wb, new Date().getFullYear());
  if (!names.includes(sheetName)) sheetName = defaultName;
  const table = RosterSheet.readTable(wb.getWorksheet(sheetName));
  churchLoad(wb);   // 주보설정·대표기도설정 시트 (church-ui.js)

  fileHandle = handle;
  loadedBytes = bytes;
  loadedVersion = versionOf(file);
  fileMissing = false;
  headers = table.headers;
  rows = table.rows.map(r => ({ id: nextId++, src: r.src, orig: [...r.vals], vals: [...r.vals], added: false }));
  deleted = 0;
  undoStack.length = 0;
  redoStack.length = 0;
  picked.clear();
  sel = null;
  if (sort.col >= headers.length) sort = { col: -1, dir: 1 };

  $("sheet").replaceChildren(...names.map(n => new Option(n, n)));
  $("sheet").value = sheetName;
  $("fname").textContent = handle.name;
  buildColumnControls();
  $("conflict").hidden = true;
  $("welcome").hidden = true;
  $("main").hidden = false;
  setSync("", handle.createWritable ? SYNC_OK : "저장하면 고친 파일을 내려받습니다");
  render();
  if (handle.kind) await idb.set("handle", handle);
}

function buildColumnControls() {
  const prev = new Map(filterEls.map(f => [f.name, f.el.value]));
  filterEls = FILTERS.map(name => ({ name, c: findCol(name) })).filter(f => f.c >= 0).map(f => {
    const el = document.createElement("select");
    el.className = "field";
    el.add(new Option(`${f.name} 전체`, ""));
    el.addEventListener("input", render);
    return { ...f, el, keep: prev.get(f.name) || "" };
  });
  $("filters").replaceChildren(...filterEls.map(f => f.el));
  statusCol = findCol("상태");
  const cellCol = findCol("셀");
  $("bulkCol").replaceChildren(...headers.map((h, i) => new Option(h || `${i + 1}열`, i)));
  $("bulkCol").value = cellCol >= 0 ? cellCol : 0;
}

async function pickFile() {
  if (changeCount() && !confirm("저장하지 않은 변경이 있습니다. 버리고 다른 파일을 열까요?")) return;
  if (!canWrite) return $("fileInput").click();
  let handle;
  try {
    [handle] = await window.showOpenFilePicker({
      types: [{ description: "엑셀 파일", accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] } }],
      excludeAcceptAllOption: true,
    });
  } catch { return; }   // 창을 닫았다
  if (await handle.requestPermission({ mode: "readwrite" }) !== "granted") {
    return toast("파일에 저장하려면 수정 권한을 허용해야 합니다", true);
  }
  sheetName = null;
  $("filePop").hidden = true;
  try { await openHandle(handle); } catch (e) { toast(`파일을 열지 못했습니다: ${e.message}`, true); }
}

// ── 저장: 읽었던 파일 그대로에 고친 표를 쓰고, 쓰기 전 지금 파일을 백업한다 ──
async function save(force = false) {
  if (!fileHandle || !changeCount() || saving) return;
  saving = true;
  try {
    const file = await fileHandle.getFile();
    if (!force && versionOf(file) !== loadedVersion) return showConflict();
    if (fileHandle.requestPermission && await fileHandle.requestPermission({ mode: "readwrite" }) !== "granted") throw new Error("파일 수정 권한이 없습니다");
    await idb.addBackup({ name: file.name, time: Date.now(), bytes: await file.arrayBuffer() });

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(loadedBytes);
    RosterSheet.writeTable(wb.getWorksheet(sheetName), {
      headers,
      rows: rows.map(r => ({ src: r.added ? null : r.src, vals: r.vals })),
    });
    churchWrite(wb);   // 바뀐 설정 시트만 다시 쓴다
    // 압축하지 않고 묶는다 — 그림은 이미 압축돼 있어 크기는 거의 같고, 다시 압축하느라 화면이 1초 멈추지 않는다
    const out = await wb.xlsx.writeBuffer({ zip: { compression: "STORE" } });
    if (fileHandle.createWritable) {
      const w = await fileHandle.createWritable();
      await w.write(out);
      await w.close();
    } else {
      const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(new Blob([out])), download: fileHandle.name });
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 10000);
      fileHandle = fileOnly(new File([out], fileHandle.name, { lastModified: Date.now() }));
    }
    await openHandle(fileHandle);
    toast(fileHandle.createWritable ? "저장했습니다" : "고친 파일을 내려받았습니다");
  } catch (e) {
    toast(`저장하지 못했습니다: ${e.message}`, true);
  } finally {
    saving = false;
  }
}

// ── 2초마다 파일이 바뀌었는지 본다 ──
// 확인할 때마다 점이 깜빡이고 마지막 확인 시각을 붙인다 — 2초마다 살아 있는지 보이게
function setSync(cls, text) {
  const el = $("sync");
  el.className = "sync " + cls;
  void el.offsetWidth;   // 같은 클래스를 다시 붙여도 깜빡임이 처음부터 돌게 한다
  el.classList.add("checking");
  $("syncText").textContent = `${text} · ${new Date().toTimeString().slice(0, 8)} 확인`;
}
function showConflict() {
  $("conflictText").textContent = `저장하지 않은 변경 ${changeCount()}건이 있습니다.`;
  $("conflict").hidden = false;
  setSync("warn", "엑셀 파일이 바뀜");
}
async function checkFile() {
  if (!fileHandle || !fileHandle.createWritable || saving || editing || editingText() || !pickEl.hidden) return;   // 고치는 중에는 다시 불러오지 않는다
  let file;
  try { file = await fileHandle.getFile(); } catch {
    fileMissing = true;
    setSync("err", "파일을 찾을 수 없습니다");
    return render();
  }
  if (fileMissing) { fileMissing = false; render(); }
  if (versionOf(file) === loadedVersion) return setSync("", SYNC_OK);
  if (changeCount()) return showConflict();
  try {
    await openHandle(fileHandle);
    toast("엑셀에서 바뀐 내용을 불러왔습니다");
  } catch (e) { setSync("err", `불러오지 못함: ${e.message}`); }
}
setInterval(checkFile, 2000);

// ── 표 그리기 ──
function changeCount() {
  let n = deleted;
  rows.forEach(r => { n += r.added ? 1 : r.vals.filter((v, c) => v !== r.orig[c]).length; });
  return n + churchChanges();
}

function filteredRows() {
  const q = $("search").value.trim();
  return rows.filter(r => (!q || r.vals.some(v => v.includes(q))) && filterEls.every(f => matchFilter(f, r)));
}

function visibleRows() {
  let out = filteredRows();
  if (sort.col >= 0) out = [...out].sort((a, b) => a.vals[sort.col].localeCompare(b.vals[sort.col], "ko", { numeric: true }) * sort.dir);
  return out;
}

const matchFilter = (f, r) => !f.el.value || (f.el.value === ACTIVE ? !r.vals[f.c].trim() : r.vals[f.c] === f.el.value);
const valuesOf = c => [...new Set(rows.map(r => r.vals[c]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "ko", { numeric: true }));

// 고를 수 있는 칸이면 고르기 창에 보일 값, 아니면 null — 명단 표와 조직도가 같이 쓴다
const optionsOf = c => c < 0 ? null : RosterSheet.choices(RosterSheet.columnKind(headers[c]), valuesOf(c));
const MARK_NOTE = { "◯": "완료", "△": "진행중" };

// ── 고르기 창: 목록에서 누르거나 ↑↓ Enter 로 고른다. items = [{ label, v?, note?, run?, cur? }] ──
const pickEl = $("pick");
let pickItems = [], pickOn = 0, pickDone = null, pickAnchor = null, pickToggled = false;
// anchor = 창을 연 칸·이름표. 그것을 다시 누르면 창이 닫히기만 하고 다시 열리지 않는다
function openPick(x, y, items, done, anchor) {
  pickAnchor = anchor;
  pickItems = items;
  pickDone = done;
  pickOn = Math.max(0, items.findIndex(it => it.cur));
  pickEl.replaceChildren(...items.map((it, i) => {
    const b = document.createElement("button");
    b.dataset.i = i;
    b.className = (it.run || it.v === "" ? "muted" : "") + (it.cur ? " cur" : "");
    b.textContent = it.label;
    if (it.note) { const n = document.createElement("small"); n.textContent = it.note; b.append(n); }
    return b;
  }));
  pickEl.hidden = false;
  pickEl.style.left = Math.min(x, innerWidth - pickEl.offsetWidth - 8) + "px";
  pickEl.style.top = Math.min(y, innerHeight - pickEl.offsetHeight - 8) + "px";
  markPick();
}
function markPick() { [...pickEl.children].forEach((b, i) => b.classList.toggle("on", i === pickOn)); }
function closePick() { pickEl.hidden = true; pickDone = null; }
function choosePick(i) {
  const it = pickItems[i], done = pickDone;
  closePick();
  if (it.run) it.run(); else done(it.v);
}
pickEl.addEventListener("click", e => { const b = e.target.closest("button"); if (b) choosePick(+b.dataset.i); });
function pickKey(e) {
  e.preventDefault();
  if (e.key === "Escape") return closePick();
  if (e.key === "Enter") return choosePick(pickOn);
  const d = { ArrowDown: 1, ArrowUp: -1 }[e.key];
  if (d) { pickOn = (pickOn + d + pickItems.length) % pickItems.length; markPick(); }
}

// 고르기 칸을 누르면 입력 대신 고르기 창
function startPick() {
  const td = grid.querySelector("td.sel");
  const opts = td && optionsOf(sel.col);
  if (!opts) return false;
  const { id, col: c } = sel, r = rows.find(r => r.id === id), kind = RosterSheet.columnKind(headers[c]);
  const items = opts.map(v => ({ v, label: v, note: MARK_NOTE[v], cur: v === r.vals[c] }));
  items.push({ v: "", label: "비우기" });
  if (kind === "pick") items.push({ label: "직접 입력…", run: () => startEdit() });
  const rect = td.getBoundingClientRect();
  openPick(rect.left, rect.bottom + 2, items, v => { const b = []; setValue(b, id, c, v); record(b); render(); }, td);
  return true;
}

let tab = "list";
$("tabs").addEventListener("click", e => {
  const b = e.target.closest("[data-tab]");
  if (!b) return;
  tab = b.dataset.tab;
  $("tabs").querySelectorAll("button").forEach(x => x.classList.toggle("on", x === b));
  render();
});

function render() {
  filterEls.forEach(f => {
    const cur = f.keep ?? f.el.value, vals = valuesOf(f.c);
    f.keep = undefined;
    f.el.length = 1;
    if (f.c === statusCol) f.el.add(new Option("출석자", ACTIVE));
    vals.forEach(v => f.el.add(new Option(v, v)));
    f.el.value = vals.includes(cur) || (cur === ACTIVE && f.c === statusCol) ? cur : "";
    f.el.classList.toggle("on", !!f.el.value);
  });
  const vis = visibleRows();
  const allPicked = vis.length > 0 && vis.every(r => picked.has(r.id));
  const span = headers.length + 1;
  let html = `<thead><tr><th class="num" data-pickall title="모두 선택"><input type="checkbox" class="box" ${allPicked ? "checked" : ""}></th>` +
    headers.map((h, i) => `<th data-sort="${i}">${esc(h)}<span class="arrow">${sort.col === i ? (sort.dir > 0 ? "▲" : "▼") : ""}</span></th>`).join("") +
    "</tr></thead><tbody>";
  vis.forEach((r, n) => {
    const cls = [r.added && "added", statusCol >= 0 && r.vals[statusCol] && "inactive", picked.has(r.id) && "checked"].filter(Boolean).join(" ");
    html += `<tr data-id="${r.id}" class="${cls}"><td class="num" data-pick="${r.id}"><span class="n">${n + 1}</span><input type="checkbox" class="box" ${picked.has(r.id) ? "checked" : ""}></td>`;
    r.vals.forEach((v, c) => {
      const cc = (!r.added && v !== r.orig[c] ? " changed" : "") + (sel && sel.id === r.id && sel.col === c ? " sel" : "");
      html += `<td class="cell${cc}" data-col="${c}">${esc(v)}</td>`;
    });
    html += "</tr>";
  });
  if (!headers.length) html += `<tr><td colspan="${span}" class="empty">이 시트의 1행에 머리글(이름·셀 등)이 없습니다</td></tr>`;
  else if (!vis.length) html += `<tr><td colspan="${span}" class="empty">조건에 맞는 사람이 없습니다</td></tr>`;
  if (headers.length) html += `<tr class="addline" data-addend><td colspan="${span}">${PLUS}사람 추가</td></tr>`;
  grid.innerHTML = html + "</tbody>";

  updateSaveButton();
  $("count").textContent = vis.length === rows.length ? `${rows.length}명` : `${vis.length} / ${rows.length}명`;
  $("undo").disabled = !undoStack.length;
  $("redo").disabled = !redoStack.length;
  $("addRow").disabled = !headers.length;
  $("selBar").hidden = picked.size === 0;
  $("picked").textContent = `${picked.size}명 선택`;
  $("bulkList").replaceChildren(...valuesOf(+$("bulkCol").value).map(v => new Option(v)));

  const org = tab === "org";
  $("bar").hidden = $("searchWrap").hidden = $("gridWrap").hidden = org;
  $("board").hidden = $("addMok").hidden = !org;
  fitRoster();
  if (org) {
    $("selBar").hidden = true;
    $("count").textContent = `${rows.length}명`;
    renderBoard();
  }
  renderChurch();   // 다른 탭은 저장 전에도 지금 명단으로 다시 만든다
}
function updateSaveButton() {
  const n = changeCount();
  $("save").disabled = !n || fileMissing;
  $("badge").hidden = !n;
  $("badge").textContent = n;
}

// ── 고치기 ──
function setValue(batch, id, c, v) {
  const r = rows.find(r => r.id === id);
  if (r.vals[c] === v) return;
  batch.push({ type: "edit", id, c, old: r.vals[c], val: v });
  r.vals[c] = v;
}
function removeRows(batch, ids) {
  ids.forEach(id => {
    const i = rows.findIndex(r => r.id === id);
    if (i < 0) return;
    batch.push({ type: "delete", row: rows[i], index: i });
    if (!rows[i].added) deleted++;
    rows.splice(i, 1);
    picked.delete(id);
  });
}
function record(batch) { if (batch.length) { undoStack.push(batch); redoStack.length = 0; } }

function startEdit(initial) {
  const td = grid.querySelector("td.sel");
  if (!td || editing) return;   // 누름 + 더블클릭이 겹쳐 두 번 열면 첫 입력이 지워지며 닫힌다
  const r = rows.find(r => r.id === sel.id);
  editing = { ...sel };
  td.innerHTML = `<input value="${esc(initial ?? r.vals[sel.col])}">`;
  const inp = td.firstChild;
  inp.focus();
  inp.setSelectionRange(inp.value.length, inp.value.length);
  inp.onkeydown = e => {
    e.stopPropagation();
    if (e.key === "Escape") { editing = null; return render(); }
    if (e.key === "Enter" || e.key === "Tab") {
      e.preventDefault();
      commit(inp.value);
      e.key === "Tab" ? move(e.shiftKey ? -1 : 1, 0) : move(0, e.shiftKey ? -1 : 1);
    }
  };
  inp.onblur = () => { if (editing) commit(inp.value); };
}
function commit(v) { const { id, col: c } = editing; editing = null; const b = []; setValue(b, id, c, v); record(b); render(); }

function move(dc, dr) {
  if (!sel) return;
  const vis = visibleRows();
  const ri = Math.min(vis.length - 1, Math.max(0, vis.findIndex(r => r.id === sel.id) + dr));
  if (ri < 0) return;
  sel = { id: vis[ri].id, col: Math.min(headers.length - 1, Math.max(0, sel.col + dc)) };
  render();
  grid.querySelector("td.sel")?.scrollIntoView({ block: "nearest" });
}

function undo() {
  const batch = undoStack.pop();
  if (!batch) return;
  [...batch].reverse().forEach(a => {
    if (a.type === "edit") rows.find(r => r.id === a.id).vals[a.c] = a.old;
    if (a.type === "delete") { rows.splice(a.index, 0, a.row); if (!a.row.added) deleted--; }
    if (a.type === "add") { rows = rows.filter(r => r !== a.row); picked.delete(a.row.id); }
  });
  redoStack.push(batch);
  render();
}
function redo() {
  const batch = redoStack.pop();
  if (!batch) return;
  batch.forEach(a => {
    if (a.type === "edit") rows.find(r => r.id === a.id).vals[a.c] = a.val;
    if (a.type === "delete") { rows.splice(rows.indexOf(a.row), 1); if (!a.row.added) deleted++; picked.delete(a.row.id); }
    if (a.type === "add") rows.splice(a.index, 0, a.row);
  });
  undoStack.push(batch);
  render();
}

function addRowAt(index) {
  if (!headers.length) return;
  const r = { id: nextId++, src: null, orig: headers.map(() => ""), vals: headers.map(() => ""), added: true };
  rows.splice(index, 0, r);
  record([{ type: "add", row: r, index }]);
  $("search").value = "";
  filterEls.forEach(f => f.el.value = "");
  sel = { id: r.id, col: 0 };
  render();
  grid.querySelector("td.sel")?.scrollIntoView({ block: "nearest" });
  startEdit();
}

// ── 이벤트 ──
grid.addEventListener("click", e => {
  if (e.target.closest("[data-pickall]")) {
    const vis = visibleRows(), all = vis.every(r => picked.has(r.id));
    vis.forEach(r => all ? picked.delete(r.id) : picked.add(r.id));
    return render();
  }
  const pk = e.target.closest("[data-pick]");
  if (pk) {
    const id = +pk.dataset.pick, vis = visibleRows();
    if (e.shiftKey && lastPick != null && vis.some(r => r.id === lastPick)) {   // Shift 로 누르면 사이 줄까지
      const a = vis.findIndex(r => r.id === lastPick), b = vis.findIndex(r => r.id === id);
      vis.slice(Math.min(a, b), Math.max(a, b) + 1).forEach(r => picked.add(r.id));
    } else picked.has(id) ? picked.delete(id) : picked.add(id);
    lastPick = id;
    return render();
  }
  const th = e.target.closest("[data-sort]");
  if (th) {
    const c = +th.dataset.sort;
    sort = sort.col !== c ? { col: c, dir: 1 } : sort.dir > 0 ? { col: c, dir: -1 } : { col: -1, dir: 1 };
    return render();
  }
  if (e.target.closest("[data-addend]")) return addRowAt(rows.length);
  const td = e.target.closest("td.cell");
  if (td && !editing) {
    if (pickToggled) { pickToggled = false; return; }
    const id = +td.parentElement.dataset.id, col = +td.dataset.col;
    if (sel && sel.id === id && sel.col === col && !optionsOf(col)) return startEdit();   // 고른 칸을 한 번 더 누르면 입력(터치 화면)
    sel = { id, col }; render(); startPick();
  }
});
grid.addEventListener("dblclick", e => { if (e.target.closest("td.cell") && !optionsOf(sel.col)) startEdit(); });

document.addEventListener("keydown", e => {
  if (!fileHandle) return;
  const mod = e.metaKey || e.ctrlKey;
  const k = e.key.toLowerCase();
  if (editing && mod && (k === "z" || k === "y")) return;   // 편집 중엔 입력칸 자체 되돌리기
  // 고르기 창(명단 표·조직도·출석표 행삶·양육): ↑↓ Enter Esc 로 고른다. 글자를 치면 창을 닫고 그 글자는 아래로 간다
  if (!pickEl.hidden) {
    if (e.key.length !== 1 && e.key !== "Process" && !e.isComposing) return pickKey(e);
    closePick();
  }
  if (view !== "roster") {   // 주보·출석·대표기도 탭: 저장만. 고치던 글자를 먼저 마친다
    if (mod && k === "s") { e.preventDefault(); if (document.activeElement) document.activeElement.blur(); save(); }
    // 출석표는 명단 칸을 고치므로 명단과 같은 되돌리기를 쓴다 (글자를 고치는 중이면 입력칸 자체 되돌리기)
    if (view === "attendance" && mod && (k === "z" || k === "y") && !editingText()) {
      e.preventDefault();
      return k === "y" || e.shiftKey ? redo() : undo();
    }
    return;
  }
  if (mod && k === "z") { e.preventDefault(); return e.shiftKey ? redo() : undo(); }
  if (mod && k === "y") { e.preventDefault(); return redo(); }
  if (mod && k === "s") { e.preventDefault(); return save(); }
  if (tab !== "list") return;
  if (e.key === "Escape" && !menu.hidden) { menu.hidden = true; return; }
  if (e.key === "Escape" && picked.size && !editing) { picked.clear(); return render(); }
  if (editing || !sel || document.activeElement.matches("input, select")) return;
  const arrows = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0], Tab: [e.shiftKey ? -1 : 1, 0] };
  if (arrows[e.key]) { e.preventDefault(); return move(...arrows[e.key]); }
  if (e.key === "Enter") { e.preventDefault(); return startPick() || startEdit(); }
  if (e.key === "Delete" || e.key === "Backspace") { const b = []; setValue(b, sel.id, sel.col, ""); record(b); return render(); }
  if (e.key === "Process" || e.isComposing) return startEdit("");   // 한글 입력기: 글자는 입력칸에서 이어서 조합된다
  if (e.key.length === 1 && !mod) { e.preventDefault(); startEdit(e.key); }
});

// 우클릭 메뉴 — 체크한 줄 위에서 누르면 체크한 사람 전체, 아니면 그 줄 하나가 대상
const menuTargets = () => picked.has(menuRow) && picked.size > 1 ? [...picked] : [menuRow];
grid.addEventListener("contextmenu", e => {
  const tr = e.target.closest("tr[data-id]");
  if (!tr || editing) return;
  e.preventDefault();
  menuRow = +tr.dataset.id;
  const n = menuTargets().length;
  $("menuDelete").textContent = n > 1 ? `선택한 ${n}명 삭제` : "삭제";
  menu.hidden = false;
  menu.style.left = Math.min(e.clientX, innerWidth - menu.offsetWidth - 8) + "px";
  menu.style.top = Math.min(e.clientY, innerHeight - menu.offsetHeight - 8) + "px";
});
menu.addEventListener("click", e => {
  const act = e.target.dataset.act;
  if (!act) return;
  menu.hidden = true;
  const i = rows.findIndex(r => r.id === menuRow);
  if (i < 0) return;
  if (act === "above") return addRowAt(i);
  if (act === "below") return addRowAt(i + 1);
  const ids = menuTargets();
  if (!confirm(ids.length > 1 ? `선택한 ${ids.length}명을 삭제할까요?` : `${nameOf(rows[i]) || "이 행"}을(를) 삭제할까요?`)) return;
  const b = []; removeRows(b, ids); record(b);
  render();
});
document.addEventListener("mousedown", e => {
  if (!menu.contains(e.target)) menu.hidden = true;
  pickToggled = !pickEl.hidden && !!pickAnchor && pickAnchor.contains(e.target);
  if (!pickEl.contains(e.target)) closePick();
  if (!$("filePop").contains(e.target) && e.target !== $("fileBtn")) $("filePop").hidden = true;
});
window.addEventListener("scroll", () => { menu.hidden = true; closePick(); }, true);

$("bulkCol").onchange = render;
$("bulkApply").onclick = () => {
  const c = +$("bulkCol").value, v = $("bulkVal").value.trim();
  const b = []; picked.forEach(id => setValue(b, id, c, v)); record(b);
  toast(`${picked.size}명의 ${headers[c]}을(를) ${v ? `'${v}'(으)로` : "빈칸으로"} 바꿨습니다`);
  $("bulkVal").value = "";
  render();
};
$("bulkDelete").onclick = () => {
  if (!confirm(`선택한 ${picked.size}명을 삭제할까요?`)) return;
  const b = []; removeRows(b, [...picked]); record(b);
  render();
};
$("clearPick").onclick = () => { picked.clear(); render(); };
$("addRow").onclick = () => addRowAt(rows.length);
$("undo").onclick = undo;
$("redo").onclick = redo;
$("save").onclick = () => save();
$("search").addEventListener("input", render);
$("takeFile").onclick = () => openHandle(fileHandle).catch(e => toast(`불러오지 못했습니다: ${e.message}`, true));
$("keepMine").onclick = () => save(true);
$("sheet").onchange = () => {
  if (changeCount() && !confirm("저장하지 않은 변경이 있습니다. 버리고 다른 시트를 열까요?")) { $("sheet").value = sheetName; return; }
  sheetName = $("sheet").value;
  openHandle(fileHandle).catch(e => toast(`시트를 열지 못했습니다: ${e.message}`, true));
};

// 파일 메뉴: 다른 파일 열기 + 저장 전 백업 내려받기
$("fileBtn").onclick = async () => {
  const pop = $("filePop");
  if (!pop.hidden) { pop.hidden = true; return; }
  $("backups").querySelectorAll("a").forEach(a => URL.revokeObjectURL(a.href));
  const list = (await idb.backups().catch(() => [])).reverse();
  $("backups").replaceChildren(...(list.length ? list.map(b => {
    const li = document.createElement("li");
    const label = document.createElement("span");
    label.textContent = `${b.name} · ${new Date(b.time).toLocaleString("ko-KR")}`;
    const a = document.createElement("a");
    a.textContent = "내려받기";
    a.download = b.name.replace(/\.xlsx$/i, "") + `_백업_${new Date(b.time).toISOString().slice(0, 19).replace(/[:T]/g, "")}.xlsx`;
    a.href = URL.createObjectURL(new Blob([b.bytes]));
    li.append(label, a);
    return li;
  }) : [Object.assign(document.createElement("li"), { textContent: "아직 저장한 적이 없습니다" })]));
  pop.hidden = false;
};
$("forget").onclick = async () => {
  if (!confirm("저장 전 백업과 기억한 파일 위치를 이 브라우저에서 지웁니다. 엑셀 파일은 그대로 남습니다.")) return;
  if (changeCount() && !confirm("저장하지 않은 변경도 사라집니다. 계속할까요?")) return;
  await idb.close();
  await new Promise(res => { const r = indexedDB.deleteDatabase("roster"); r.onsuccess = r.onerror = r.onblocked = res; });
  window.removeEventListener("beforeunload", warnUnsaved);
  location.reload();
};
$("pickOther").onclick = pickFile;
$("fileInput").onchange = () => {
  const file = $("fileInput").files[0];
  $("fileInput").value = "";
  if (!file) return;
  sheetName = null;
  $("filePop").hidden = true;
  openHandle(fileOnly(file)).catch(e => toast(`파일을 열지 못했습니다: ${e.message}`, true));
};
$("openFile").onclick = pickFile;

let toastTimer;
function toast(msg, err = false) {
  const t = $("toast");
  t.textContent = msg;
  t.className = "toast show" + (err ? " err" : "");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove("show"), err ? 5000 : 2000);
}
function warnUnsaved(e) { if (changeCount()) e.preventDefault(); }
window.addEventListener("beforeunload", warnUnsaved);

// ── 시작: 지난번 파일이 있으면 바로 열거나 「다시 열기」를 보인다 ──
(async () => {
  if (!canWrite) {
    $("welcomeText").textContent = "이 브라우저는 파일에 바로 저장하지 못해서, 저장하면 고친 엑셀 파일을 내려받습니다. 파일은 이 기기 안에서만 열립니다.";
    return;
  }
  const handle = await idb.get("handle").catch(() => null);
  if (!handle) return;
  if (await handle.queryPermission({ mode: "readwrite" }) === "granted") {
    return openHandle(handle).catch(() => {});
  }
  $("reopen").textContent = `${handle.name} 다시 열기`;
  $("reopen").hidden = false;
  $("openFile").textContent = "다른 파일 열기";
  $("reopen").onclick = async () => {
    if (await handle.requestPermission({ mode: "readwrite" }) !== "granted") return;
    openHandle(handle).catch(e => toast(`파일을 열지 못했습니다: ${e.message}`, true));
  };
})();
