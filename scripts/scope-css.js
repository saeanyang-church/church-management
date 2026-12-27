// 원래 Thymeleaf 화면 CSS 를 화면 범위(#view-…)로 감싸 web/ 에 쓴다.
// node scripts/scope-css.js src/main/resources/static/weekly-bulletin.css "#view-bulletin" web/bulletin.css  (attendance → #view-attendance, representative-prayer → #view-prayer)
// body/html/:root → scope, @page 는 버린다(인쇄 용지는 church.css 가 이름 붙은 page 로 정한다), @keyframes·@font-face 는 그대로.
const fs = require("fs");
const [src, scope, out] = process.argv.slice(2);
const css = fs.readFileSync(src, "utf8").replace(/\/\*[\s\S]*?\*\//g, "");
const notes = [];

function scopeSel(sel) {
  return sel.split(",").map(s => s.trim()).filter(Boolean).map(s => {
    if (/^(html|body|:root)\b/.test(s)) { notes.push(s); return s.replace(/^(html\s+body|html|body|:root)/, scope); }
    if (s === "*" || /^\*(::?\w+)?$/.test(s)) return `${scope} ${s}, ${scope}`;
    return `${scope} ${s}`;
  }).join(", ");
}

// 블록 단위로 훑는다: 선택자 { … } 또는 @규칙 { … }
function walk(text) {
  let i = 0, res = "";
  while (i < text.length) {
    const open = text.indexOf("{", i);
    if (open < 0) { res += text.slice(i); break; }
    const head = text.slice(i, open).trim();
    let depth = 1, j = open + 1;
    while (j < text.length && depth) { if (text[j] === "{") depth++; else if (text[j] === "}") depth--; j++; }
    const body = text.slice(open + 1, j - 1);
    if (head.startsWith("@page")) notes.push("버림 " + head);
    else if (/^@(media|supports)/.test(head)) res += `${head} {\n${walk(body)}}\n`;
    else if (head.startsWith("@")) res += `${head} {${body}}\n`;
    else if (head) res += `${scopeSel(head)} {${body}}\n`;
    i = j;
  }
  return res;
}
fs.writeFileSync(out, `/* ${src.split("/").pop()} 를 ${scope} 범위로 감싼 것 — 손으로 고치지 말고 원본을 고친 뒤 scripts/scope-css.js 로 다시 만든다 */\n` + walk(css));
console.log(out, "| body·html·:root 바꾼 선택자:", [...new Set(notes)].join(" ; "));
