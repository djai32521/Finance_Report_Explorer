/* AI 재무 리포트 탐색기 — Google AI Studio(Gemini API) 장부 분석 · 재무 스토리 · 자연어 질의
 * 서버 없이 브라우저에서 Gemini REST API를 직접 호출합니다.
 * 원칙: 숫자 계산은 브라우저가, 해석과 질의 변환은 Gemini가. */
const $ = (s) => document.querySelector(s);
const API = "https://generativelanguage.googleapis.com/v1beta/models/";
const XLSX_URL = "https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs";
const PALETTE = ["#1e3a8a", "#d97706", "#0f766e", "#be123c", "#7c3aed", "#0369a1", "#65a30d", "#c2410c", "#475569", "#db2777", "#0891b2", "#a16207"];
const FIELDS = ["date", "amount", "category", "type", "dept", "memo"];
const LS = "fre.";

const params = new URLSearchParams(location.search);
const stored = JSON.parse(localStorage.getItem(LS + "data") || "null");
const state = {
  lang: params.get("lang") || localStorage.getItem(LS + "lang") || "ko",
  key: localStorage.getItem(LS + "key") || "",
  model: localStorage.getItem(LS + "model") || "gemini-2.5-flash",
  raw: stored?.raw || null,          // { headers: [], rows: [[]] }
  map: stored?.map || {},            // field -> column index
  source: stored?.source || "",      // "demo" | file name
  currency: stored?.currency || "KRW",
  story: stored?.story || null,
  data: [],
  tab: params.get("tab") || "story",
  ex: { group: "category", type: "expense", from: "", to: "", q: "" },
};
const t = (k, v) => { let s = I18N[state.lang][k] ?? I18N.ko[k] ?? k; if (v) for (const [a, b] of Object.entries(v)) s = String(s).replace(`{${a}}`, b); return s; };
const locale = () => (state.lang === "ko" ? "ko-KR" : "en-US");
const esc = (s = "") => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
function toast(msg) { const el = $("#toast"); el.textContent = msg; el.classList.add("on"); clearTimeout(toast.h); toast.h = setTimeout(() => el.classList.remove("on"), 2800); }
function persist() {
  try { localStorage.setItem(LS + "data", JSON.stringify({ raw: state.raw, map: state.map, source: state.source, currency: state.currency, story: state.story })); }
  catch { toast("localStorage quota"); }
}

/* ---------- 숫자·날짜 서식 ---------- */
function fmt(n) {
  if (state.currency === "NONE") return Math.round(n).toLocaleString(locale());
  return new Intl.NumberFormat(locale(), { style: "currency", currency: state.currency, maximumFractionDigits: 0 }).format(n);
}
function fmtS(n) {
  const o = { notation: "compact", maximumSignificantDigits: 3 };
  if (state.currency !== "NONE") Object.assign(o, { style: "currency", currency: state.currency });
  return new Intl.NumberFormat(locale(), o).format(n);
}
const josa = (w, a, b) => { const c = String(w).charCodeAt(String(w).length - 1); return w + (c >= 0xac00 && c <= 0xd7a3 ? ((c - 0xac00) % 28 ? a : b) : /[0-9a-z]$/i.test(w) ? b : a); };
function niceScale(lo, hi, n = 4) {
  const raw = (hi - lo || 1) / n, mag = 10 ** Math.floor(Math.log10(raw)), f = raw / mag;
  const step = (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * mag;
  const a = Math.floor(lo / step) * step, b = Math.ceil(hi / step) * step; const ticks = [];
  for (let v = a; v <= b + step / 2; v += step) ticks.push(Math.round(v * 1e6) / 1e6);
  return { lo: a, hi: b, ticks };
}
const pct = (a, b) => (b ? Math.round((a / b) * 1000) / 10 : 0);
const MON_EN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const mShort = (m) => (state.lang === "ko" ? `${+m.slice(5)}월` : MON_EN[+m.slice(5) - 1]);
const mLong = (m) => (state.lang === "ko" ? `${m.slice(0, 4)}년 ${+m.slice(5)}월` : `${MON_EN[+m.slice(5) - 1]} ${m.slice(0, 4)}`);

/* ---------- Gemini 호출 ---------- */
async function gemini(prompt, schema, temperature = 0.2) {
  if (!state.key) throw new Error(t("needKey"));
  const body = { contents: [{ role: "user", parts: [{ text: prompt }] }], generationConfig: { temperature } };
  if (schema) Object.assign(body.generationConfig, { responseMimeType: "application/json", responseSchema: schema });
  const r = await fetch(API + encodeURIComponent(state.model) + ":generateContent", {
    method: "POST",
    headers: { "Content-Type": "application/json", "x-goog-api-key": state.key },
    body: JSON.stringify(body),
  });
  const j = await r.json();
  if (!r.ok) throw new Error(j.error?.message || r.statusText);
  const text = j.candidates?.[0]?.content?.parts?.map((p) => p.text || "").join("") || "";
  return schema ? JSON.parse(text) : text;
}

/* ---------- 파일 읽기: CSV / TSV / XLSX / 붙여넣기 ---------- */
function parseDelimited(text) {
  text = text.replace(/^\uFEFF/, "");
  const first = text.split(/\r?\n/)[0] || "";
  const d = [["\t", (first.match(/\t/g) || []).length], [",", (first.match(/,/g) || []).length], [";", (first.match(/;/g) || []).length]].sort((a, b) => b[1] - a[1])[0][0];
  const rows = []; let row = [], cell = "", q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
    else if (c === '"') q = true;
    else if (c === d) { row.push(cell); cell = ""; }
    else if (c === "\n" || c === "\r") { if (c === "\r" && text[i + 1] === "\n") i++; row.push(cell); rows.push(row); row = []; cell = ""; }
    else cell += c;
  }
  if (cell || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.some((c) => String(c).trim() !== ""));
}
async function readFile(file) {
  let rows;
  if (/\.xlsx?$/i.test(file.name)) {
    toast(t("xlsxLoading"));
    const XLSX = await import(XLSX_URL);
    const wb = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true });
    rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: "" });
    rows = rows.filter((r) => r.some((c) => String(c).trim() !== ""));
  } else rows = parseDelimited(await file.text());
  loadRows(rows, file.name);
}
function loadRows(rows, source) {
  if (!rows || rows.length < 2) return toast(t("badFile"));
  const headers = rows[0].map((h, i) => String(h).trim() || `col${i + 1}`);
  state.raw = { headers, rows: rows.slice(1) };
  state.map = autoMap(headers, state.raw.rows);
  state.source = source; state.story = null;
  rebuild();
  if (!state.data.length) toast(t("badFile")); else if (source !== "demo") toast(t("loaded", { n: state.data.length }));
}

/* ---------- 열 자동 매핑 & 정규화 ---------- */
const HINTS = {
  date: /date|날짜|일자|거래일|^day|기준일/i,
  amount: /amount|금액|amt|value|합계|krw|usd|원화|^sum/i,
  category: /categor|account|계정|카테고리|항목|분류|과목/i,
  type: /^type|구분|유형|kind|in.?out|입출|수입.?지출/i,
  dept: /dept|department|부서|팀|division|team|사업부|지점/i,
  memo: /memo|desc|적요|내용|비고|note|거래처|description/i,
};
function autoMap(headers, rows) {
  const m = {}; const used = new Set();
  for (const f of FIELDS) { const i = headers.findIndex((h, k) => !used.has(k) && HINTS[f].test(h)); if (i >= 0) { m[f] = i; used.add(i); } }
  const sample = rows.slice(0, 30);
  if (m.amount == null) { const i = headers.findIndex((_, k) => !used.has(k) && sample.filter((r) => !isNaN(parseAmount(r[k]))).length > sample.length * 0.8); if (i >= 0) { m.amount = i; used.add(i); } }
  if (m.date == null) { const i = headers.findIndex((_, k) => !used.has(k) && sample.filter((r) => parseDate(r[k])).length > sample.length * 0.8); if (i >= 0) { m.date = i; used.add(i); } }
  if (m.category == null) { const i = headers.findIndex((_, k) => !used.has(k)); if (i >= 0) { m.category = i; used.add(i); } }
  return m;
}
function parseAmount(v) {
  if (typeof v === "number") return v;
  let s = String(v ?? "").trim(); if (!s) return NaN;
  const neg = /^\(.*\)$/.test(s) || /^-|−/.test(s);
  s = s.replace(/[^\d.]/g, "");
  const n = parseFloat(s); return isNaN(n) ? NaN : neg ? -n : n;
}
const pad = (n) => String(n).padStart(2, "0");
function parseDate(v) {
  if (v instanceof Date && !isNaN(v)) return `${v.getFullYear()}-${pad(v.getMonth() + 1)}-${pad(v.getDate())}`;
  if (typeof v === "number" && v > 20000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 86400000)); return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`; }
  const s = String(v ?? "").trim(); let m;
  if ((m = s.match(/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})/))) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`;
  if ((m = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})/))) return `${m[3]}-${pad(m[1])}-${pad(m[2])}`;
  if ((m = s.match(/^(\d{4})[-./](\d{1,2})$/))) return `${m[1]}-${pad(m[2])}-01`;
  if ((m = s.match(/^(\d{4})(\d{2})(\d{2})$/))) return `${m[1]}-${m[2]}-${m[3]}`;
  return "";
}
const REV = /수입|매출|수익|입금|revenue|income|sales|credit|^in$|inflow/i;
const EXP = /지출|비용|출금|경비|expense|cost|debit|^out$|outflow|spend/i;
function normalize() {
  const { raw, map } = state; if (!raw) return [];
  const cell = (r, f) => (map[f] != null && map[f] >= 0 ? r[map[f]] : "");
  return raw.rows.map((r) => {
    const date = parseDate(cell(r, "date")); const a = parseAmount(cell(r, "amount"));
    if (!date || isNaN(a) || a === 0) return null;
    const tv = String(cell(r, "type") || "");
    const type = REV.test(tv) ? "revenue" : EXP.test(tv) ? "expense" : a < 0 ? "expense" : "revenue";
    return { date, month: date.slice(0, 7), category: String(cell(r, "category") || "-").trim() || "-", dept: String(cell(r, "dept") || "-").trim() || "-", memo: String(cell(r, "memo") || ""), type, amount: Math.abs(a) };
  }).filter(Boolean).sort((a, b) => a.date.localeCompare(b.date));
}
function rebuild() {
  state.data = normalize();
  const ms = months();
  if (!ms.includes(state.ex.from)) state.ex.from = ms[0] || "";
  if (!ms.includes(state.ex.to)) state.ex.to = ms[ms.length - 1] || "";
  persist(); render();
}
const months = () => [...new Set(state.data.map((r) => r.month))].sort();
const uniq = (f) => [...new Set(state.data.map((r) => r[f]))];

/* ---------- 계산 엔진 (Explorer와 질의 스튜디오가 공유) ---------- */
function compute(spec) {
  const has = (list, v) => !list?.length || list.some((x) => String(v).toLowerCase() === String(x).toLowerCase() || String(v).toLowerCase().includes(String(x).toLowerCase()));
  let rows = state.data.filter((r) => (!spec.from || r.month >= spec.from) && (!spec.to || r.month <= spec.to) && has(spec.categories, r.category) && has(spec.depts, r.dept));
  if (spec.type === "revenue" || spec.type === "expense") rows = rows.filter((r) => r.type === spec.type);
  const val = (r) => (spec.type === "net" && r.type === "expense" ? -r.amount : r.amount);
  const keyOf = { month: (r) => r.month, category: (r) => r.category, dept: (r) => r.dept, type: (r) => t("types")[r.type], none: () => t("total") }[spec.groupBy || "none"] || (() => t("total"));
  const g = new Map();
  for (const r of rows) { const k = keyOf(r); const o = g.get(k) || { sum: 0, n: 0 }; o.sum += val(r); o.n++; g.set(k, o); }
  const agg = spec.agg || "sum";
  let items = [...g].map(([key, o]) => ({ key, value: agg === "count" ? o.n : agg === "avg" ? o.sum / o.n : o.sum, n: o.n }));
  const sort = spec.sort || (spec.groupBy === "month" ? "chrono" : "desc");
  items.sort(sort === "chrono" ? (a, b) => String(a.key).localeCompare(String(b.key)) : sort === "asc" ? (a, b) => a.value - b.value : (a, b) => b.value - a.value);
  if (spec.limit > 0) items = items.slice(0, spec.limit);
  const total = agg === "count" ? rows.length : rows.reduce((s, r) => s + val(r), 0) / (agg === "avg" ? rows.length || 1 : 1);
  return { items, total, n: rows.length, agg };
}
function stats() {
  const ms = months(); const D = state.data;
  const monthly = ms.map((m) => { const rs = D.filter((r) => r.month === m); const revenue = rs.filter((r) => r.type === "revenue").reduce((s, r) => s + r.amount, 0); const expense = rs.filter((r) => r.type === "expense").reduce((s, r) => s + r.amount, 0); return { month: m, revenue, expense, net: revenue - expense }; });
  const revenue = monthly.reduce((s, m) => s + m.revenue, 0), expense = monthly.reduce((s, m) => s + m.expense, 0);
  const byCat = (type) => compute({ groupBy: "category", type }).items.map(({ key, value }) => ({ account: key, amount: Math.round(value) }));
  return { months: ms, monthly, revenue, expense, net: revenue - expense, margin: pct(revenue - expense, revenue), revByCat: byCat("revenue"), expByCat: byCat("expense") };
}

/* ---------- 차트 (의존성 없는 SVG) ---------- */
function trendSVG(S, w = 640, h = 260) {
  const M = S.monthly; if (!M.length) return `<p class="muted">${t("noData")}</p>`;
  const L = 58, R = 10, T = 26, B = 28, iw = w - L - R, ih = h - T - B;
  const sc = niceScale(Math.min(0, ...M.map((m) => m.net)), Math.max(...M.map((m) => Math.max(m.revenue, m.expense, m.net)), 1)), hi = sc.hi, lo = sc.lo;
  const y = (v) => T + ih - ((v - lo) / (hi - lo)) * ih; const bw = iw / M.length;
  let g = "";
  for (const v of sc.ticks) { g +=`<line x1="${L}" x2="${w - R}" y1="${y(v)}" y2="${y(v)}" class="grid"/><text x="${L - 6}" y="${y(v) + 4}" class="ax" text-anchor="end">${fmtS(v)}</text>`; }
  g += `<line x1="${L}" x2="${w - R}" y1="${y(0)}" y2="${y(0)}" class="zero"/>`;
  M.forEach((m, i) => {
    const x = L + i * bw, b = Math.min(18, bw * 0.34);
    g += `<rect x="${x + bw / 2 - b - 1}" y="${y(m.revenue)}" width="${b}" height="${Math.max(0, y(0) - y(m.revenue))}" rx="3" fill="#1e3a8a"><title>${mLong(m.month)} ${t("revenue")} ${fmt(m.revenue)}</title></rect>`;
    g += `<rect x="${x + bw / 2 + 1}" y="${y(m.expense)}" width="${b}" height="${Math.max(0, y(0) - y(m.expense))}" rx="3" fill="#f59e0b"><title>${mLong(m.month)} ${t("expense")} ${fmt(m.expense)}</title></rect>`;
    g += `<text x="${x + bw / 2}" y="${h - 8}" class="ax" text-anchor="middle">${mShort(m.month)}</text>`;
  });
  const pts = M.map((m, i) => `${L + i * bw + bw / 2},${y(m.net)}`).join(" ");
  g += `<polyline points="${pts}" fill="none" stroke="#0f766e" stroke-width="2.5"/>` + M.map((m, i) => `<circle cx="${L + i * bw + bw / 2}" cy="${y(m.net)}" r="3.5" fill="${m.net < 0 ? "#be123c" : "#0f766e"}"><title>${mLong(m.month)} ${t("net")} ${fmt(m.net)}</title></circle>`).join("");
  const lg = [["#1e3a8a", t("revenue")], ["#f59e0b", t("expense")], ["#0f766e", t("net")]].map(([c, l], i) => `<rect x="${L + i * 92}" y="4" width="12" height="12" rx="3" fill="${c}"/><text x="${L + 18 + i * 92}" y="14" class="ax">${l}</text>`).join("");
  return `<svg viewBox="0 0 ${w} ${h}" class="svgc" role="img">${lg}${g}</svg>`;
}
function lineSVG(items, { w = 640, h = 220, percent = false } = {}) {
  if (!items.length) return `<p class="muted">${t("noData")}</p>`;
  const L = 58, R = 14, T = 16, B = 28, iw = w - L - R, ih = h - T - B;
  const vs = items.map((d) => d.value); const sc = niceScale(Math.min(...vs, 0), Math.max(...vs, 0), 3), hi = sc.hi, lo = sc.lo; const span = hi - lo || 1;
  const y = (v) => T + ih - ((v - lo) / span) * ih; const x = (i) => L + (items.length === 1 ? iw / 2 : (i * iw) / (items.length - 1));
  const f = (v) => (percent ? `${Math.round(v)}%` : fmtS(v));
  let g = "";
  for (const v of sc.ticks) { g +=`<line x1="${L}" x2="${w - R}" y1="${y(v)}" y2="${y(v)}" class="grid"/><text x="${L - 6}" y="${y(v) + 4}" class="ax" text-anchor="end">${f(v)}</text>`; }
  if (lo < 0) g += `<line x1="${L}" x2="${w - R}" y1="${y(0)}" y2="${y(0)}" class="zero"/>`;
  const pts = items.map((d, i) => `${x(i)},${y(d.value)}`).join(" ");
  g += `<polygon points="${x(0)},${y(Math.max(lo, 0))} ${pts} ${x(items.length - 1)},${y(Math.max(lo, 0))}" fill="rgba(30,58,138,.08)"/><polyline points="${pts}" fill="none" stroke="#1e3a8a" stroke-width="2.5"/>`;
  items.forEach((d, i) => { g += `<circle cx="${x(i)}" cy="${y(d.value)}" r="3.5" fill="${d.value < 0 ? "#be123c" : "#1e3a8a"}"><title>${esc(d.key)} ${percent ? f(d.value) : fmt(d.value)}</title></circle><text x="${x(i)}" y="${h - 8}" class="ax" text-anchor="middle">${/^\d{4}-\d{2}$/.test(d.key) ? mShort(d.key) : esc(String(d.key).slice(0, 6))}</text>`; });
  return `<svg viewBox="0 0 ${w} ${h}" class="svgc" role="img">${g}</svg>`;
}
function hbars(items, { top = 8, color } = {}) {
  if (!items.length) return `<p class="muted">${t("noData")}</p>`;
  const list = items.slice(0, top); const max = Math.max(...list.map((d) => Math.abs(d.value)), 1);
  return `<div class="hbars">${list.map((d, i) => `<div class="hb"><span class="k">${/^\d{4}-\d{2}$/.test(d.key) ? mLong(d.key) : esc(d.key)}</span><div class="t"><div class="f" style="width:${(Math.abs(d.value) / max) * 100}%;background:${d.value < 0 ? "#be123c" : color || PALETTE[i % PALETTE.length]}"></div></div><b>${fmtS(d.value)}</b></div>`).join("")}</div>`;
}
function donut(items) {
  const total = items.reduce((a, b) => a + b.value, 0);
  if (!total) return `<p class="muted">${t("noData")}</p>`;
  const R = 70, C = 2 * Math.PI * R; let off = 0;
  const arcs = items.map((d, i) => { const len = (d.value / total) * C; const s = `<circle r="${R}" cx="100" cy="100" fill="none" stroke="${PALETTE[i % PALETTE.length]}" stroke-width="34" stroke-dasharray="${len} ${C - len}" stroke-dashoffset="${-off}" transform="rotate(-90 100 100)"><title>${esc(d.key)} ${fmt(d.value)}</title></circle>`; off += len; return s; }).join("");
  const legend = items.map((d, i) => `<li><i style="background:${PALETTE[i % PALETTE.length]}"></i>${esc(d.key)}<b>${Math.round((d.value / total) * 100)}%</b><span>${fmtS(d.value)}</span></li>`).join("");
  return `<div class="donut"><svg viewBox="0 0 200 200">${arcs}<text x="100" y="96" text-anchor="middle" class="dl">${t("expense")}</text><text x="100" y="118" text-anchor="middle" class="dv">${fmtS(total)}</text></svg><ul class="legend">${legend}</ul></div>`;
}
function chartFor(kind, S) {
  switch (kind) {
    case "trend": return trendSVG(S, 1000, 250);
    case "mix": return donut(compute({ groupBy: "category", type: "expense" }).items);
    case "revenue_mix": return hbars(compute({ groupBy: "category", type: "revenue" }).items, { color: "#1e3a8a" });
    case "top_expenses": return hbars(compute({ groupBy: "category", type: "expense", limit: 5 }).items, { color: "#d97706" });
    case "margin": return lineSVG(S.monthly.map((m) => ({ key: m.month, value: pct(m.net, m.revenue) })), { percent: true });
    default: return "";
  }
}

/* ---------- 재무 스토리 ---------- */
const STORY_SCHEMA = {
  type: "OBJECT",
  properties: {
    headline: { type: "STRING", description: "한 해를 요약하는 한 문장 헤드라인" },
    chapters: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        properties: {
          title: { type: "STRING" },
          highlight: { type: "STRING", description: "챕터를 대표하는 짧은 수치. 예: +32%, ₩4.8천만" },
          body: { type: "STRING", description: "2~3문장, 제공된 숫자만 인용" },
          chart: { type: "STRING", enum: ["trend", "mix", "revenue_mix", "top_expenses", "margin", "none"] },
        },
        required: ["title", "body", "chart"],
      },
    },
  },
  required: ["headline", "chapters"],
};
async function genStory() {
  if (!state.data.length) return toast(t("needData"));
  if (!state.key) { state.story = templateStory(); persist(); renderStory(); toast(t("needKey")); return; }
  const S = stats(); const box = $("#story"); box.innerHTML = `<p class="muted">${t("thinking")}</p>`;
  const biggest = [...state.data].filter((r) => r.type === "expense").sort((a, b) => b.amount - a.amount).slice(0, 5).map(({ date, category, dept, memo, amount }) => ({ date, category, dept, memo, amount }));
  const payload = { period: `${S.months[0]} ~ ${S.months[S.months.length - 1]}`, currency: state.currency, totals: { revenue: S.revenue, expense: S.expense, net: S.net, marginPct: S.margin }, monthly: S.monthly, revenueByAccount: S.revByCat, expenseByAccount: S.expByCat, byDept: compute({ groupBy: "dept", type: "net" }).items.map(({ key, value }) => ({ dept: key, net: Math.round(value) })), largestExpenses: biggest };
  try {
    const r = await gemini(`당신은 스타트업 CFO이자 데이터 저널리스트입니다. 아래 장부 요약 통계(JSON)로 경영진이 3분 안에 읽을 '재무 스토리'를 ${t("lang")}로 쓰세요.
- 4~5개 챕터: ①한 해 요약 ②가장 좋았던 달과 나빴던 달(원인 추정) ③매출을 이끈 계정 ④비용 구조 ⑤다음 분기 제언
- 숫자는 반드시 아래 데이터에 있는 값이나 그 값으로 계산한 비율만 쓰고, 금액은 ${state.currency} 기준으로 읽기 쉽게 표기
- chart는 챕터 내용을 가장 잘 보여 주는 차트 하나를 고르세요 (trend=월별 손익, margin=월별 이익률, revenue_mix=매출 계정, top_expenses=비용 상위, mix=비용 구성)
데이터: ${JSON.stringify(payload)}`, STORY_SCHEMA, 0.4);
    state.story = { ...r, ai: true }; persist(); renderStory();
  } catch (e) { box.innerHTML = `<p class="err">${t("fail")}: ${esc(e.message)}</p>`; }
}
function templateStory() {
  const S = stats(); if (!S.months.length) return null;
  const ko = state.lang === "ko"; const M = S.monthly; const half = Math.floor(M.length / 2);
  const best = [...M].sort((a, b) => b.net - a.net)[0], worst = [...M].sort((a, b) => a.net - b.net)[0];
  const cause = state.data.filter((r) => r.month === worst.month && r.type === "expense").sort((a, b) => b.amount - a.amount)[0];
  const growth = S.revByCat.map(({ account }) => {
    const sum = (ms) => state.data.filter((r) => r.type === "revenue" && r.category === account && ms.includes(r.month)).reduce((s, r) => s + r.amount, 0);
    const h1 = sum(S.months.slice(0, half)), h2 = sum(S.months.slice(half)); return { account, h1, h2, g: h1 ? pct(h2 - h1, h1) : 0 };
  }).sort((a, b) => b.g - a.g)[0];
  const topR = S.revByCat[0], topE = S.expByCat[0], top3 = S.expByCat.slice(0, 3);
  const last3 = M.slice(-3).reduce((s, m) => s + m.net, 0) / Math.min(3, M.length), avg = S.net / M.length;
  const period = ko ? `${mLong(S.months[0])}~${mLong(S.months[S.months.length - 1])}` : `${mLong(S.months[0])} – ${mLong(S.months[S.months.length - 1])}`;
  return ko ? {
    headline: `${period}: 매출 ${fmtS(S.revenue)}, 순이익률 ${S.margin}% — ${josa(growth.account, "이", "가")} 하반기 성장을 이끌었다`,
    chapters: [
      { title: "한 해 요약", highlight: `${S.margin}%`, chart: "trend", body: `이 기간 매출은 ${fmt(S.revenue)}, 비용은 ${fmt(S.expense)}이고 순이익은 ${fmt(S.net)}입니다. 순이익률은 ${S.margin}%이며 ${M.filter((m) => m.net < 0).length}개월은 적자였습니다.` },
      { title: "가장 좋았던 달, 가장 아팠던 달", highlight: fmtS(worst.net), chart: "margin", body: `최고의 달은 ${mLong(best.month)}(순이익 ${fmt(best.net)}), 가장 나빴던 달은 ${mLong(worst.month)}(${fmt(worst.net)})입니다.${cause ? ` 그 달의 최대 지출은 ${cause.category} ${fmt(cause.amount)}${cause.memo ? `(${cause.memo})` : ""}로, 일회성 투자가 손익을 끌어내렸습니다.` : ""}` },
      { title: "매출의 엔진", highlight: `+${growth.g}%`, chart: "revenue_mix", body: `가장 큰 매출 계정은 ${topR.account}(${fmtS(topR.amount)}, 비중 ${pct(topR.amount, S.revenue)}%)입니다. 성장 속도로는 ${josa(growth.account, "이", "가")} 하반기 매출 ${fmtS(growth.h2)}로 상반기 대비 ${growth.g}% 늘어 가장 빨랐습니다.` },
      { title: "비용 구조", highlight: `${pct(topE.amount, S.expense)}%`, chart: "top_expenses", body: `비용의 ${pct(topE.amount, S.expense)}%는 ${topE.account}입니다. 상위 3개 계정(${top3.map((c) => c.account).join(", ")})이 전체 비용의 ${pct(top3.reduce((s, c) => s + c.amount, 0), S.expense)}%를 차지합니다.` },
      { title: "다음 분기를 위한 제언", highlight: fmtS(last3), chart: "none", body: `최근 3개월 평균 순이익은 ${fmt(last3)}로 연평균 ${fmt(avg)}보다 ${last3 >= avg ? "높습니다. 성장 채널(" + growth.account + ")에 대한 투자를 유지하되" : "낮습니다. 비용 상위 계정을 점검하고"} ${topE.account} 비중을 1~2%p 낮추는 목표를 세워 보세요.` },
    ],
  } : {
    headline: `${period}: revenue ${fmtS(S.revenue)}, ${S.margin}% net margin — ${growth.account} powered the second half`,
    chapters: [
      { title: "The year at a glance", highlight: `${S.margin}%`, chart: "trend", body: `Revenue reached ${fmt(S.revenue)} against ${fmt(S.expense)} in expenses, leaving ${fmt(S.net)} in net profit. The net margin was ${S.margin}%, with ${M.filter((m) => m.net < 0).length} loss-making month(s).` },
      { title: "Best month, toughest month", highlight: fmtS(worst.net), chart: "margin", body: `The best month was ${mLong(best.month)} (net ${fmt(best.net)}); the toughest was ${mLong(worst.month)} (${fmt(worst.net)}).${cause ? ` Its largest outflow was ${cause.category} at ${fmt(cause.amount)}${cause.memo ? ` (${cause.memo})` : ""} — a one-off investment that dragged the month down.` : ""}` },
      { title: "The revenue engine", highlight: `+${growth.g}%`, chart: "revenue_mix", body: `${topR.account} is the largest revenue line (${fmtS(topR.amount)}, ${pct(topR.amount, S.revenue)}% of sales). The fastest grower was ${growth.account}: ${fmtS(growth.h2)} in the second half, up ${growth.g}% on the first.` },
      { title: "Cost structure", highlight: `${pct(topE.amount, S.expense)}%`, chart: "top_expenses", body: `${topE.account} accounts for ${pct(topE.amount, S.expense)}% of all costs. The top three accounts (${top3.map((c) => c.account).join(", ")}) make up ${pct(top3.reduce((s, c) => s + c.amount, 0), S.expense)}% of spend.` },
      { title: "What to do next quarter", highlight: fmtS(last3), chart: "none", body: `Average net profit over the last three months was ${fmt(last3)}, ${last3 >= avg ? "above" : "below"} the period average of ${fmt(avg)}. ${last3 >= avg ? `Keep investing in ${growth.account}, ` : "Review the top cost accounts, "}and set a goal to trim ${topE.account} by 1–2 percentage points of total spend.` },
    ],
  };
}
function renderStory() {
  const box = $("#story"); const st = state.story;
  if (!st) { box.innerHTML = `<p class="muted">${t("storyEmpty")}</p>`; return; }
  const S = stats();
  box.innerHTML = `${st.ai ? "" : `<p class="badge">${t("storyDemo")}</p>`}<h2 class="headline">${esc(st.headline)}</h2>
  <div class="chapters">${st.chapters.map((c, i) => `<article class="chap ${c.chart === "none" ? "nochart" : ""}"><div class="ct"><span class="no">${String(i + 1).padStart(2, "0")}</span><h4>${esc(c.title)}</h4>${c.highlight ? `<b class="hl">${esc(c.highlight)}</b>` : ""}</div><p>${esc(c.body)}</p>${c.chart !== "none" ? `<div class="mini">${chartFor(c.chart, S)}</div>` : ""}</article>`).join("")}</div>`;
}

/* ---------- 자연어 질의 스튜디오 ---------- */
const SPEC_SCHEMA = {
  type: "OBJECT",
  properties: {
    title: { type: "STRING", description: "결과 제목(사용자 언어)" },
    groupBy: { type: "STRING", enum: ["month", "category", "dept", "type", "none"] },
    type: { type: "STRING", enum: ["revenue", "expense", "net", "all"] },
    agg: { type: "STRING", enum: ["sum", "avg", "count"] },
    categories: { type: "ARRAY", items: { type: "STRING" }, description: "필터할 계정 이름(목록에 있는 값 그대로). 없으면 빈 배열" },
    depts: { type: "ARRAY", items: { type: "STRING" }, description: "필터할 부서 이름. 없으면 빈 배열" },
    from: { type: "STRING", description: "YYYY-MM 시작 월, 없으면 빈 문자열" },
    to: { type: "STRING", description: "YYYY-MM 끝 월, 없으면 빈 문자열" },
    sort: { type: "STRING", enum: ["desc", "asc", "chrono"] },
    limit: { type: "INTEGER", description: "상위 N개, 제한 없으면 0" },
    chart: { type: "STRING", enum: ["bar", "line", "number", "table"] },
  },
  required: ["title", "groupBy", "type", "agg", "sort", "chart"],
};
function localSpec(q) {
  const s = q.toLowerCase(); const ms = months(); const year = (ms[ms.length - 1] || "").slice(0, 4);
  const spec = { title: q, groupBy: "category", type: "all", agg: "sum", categories: [], depts: [], from: "", to: "", sort: "desc", limit: 0, chart: "bar" };
  if (/월별|매월|추이|monthly|trend|by month|per month/.test(s)) spec.groupBy = "month";
  else if (/부서|department|dept|team/.test(s)) spec.groupBy = "dept";
  else if (/계정|항목|카테고리|account|categor/.test(s)) spec.groupBy = "category";
  else if (/얼마|총|합계|how much|total/.test(s)) spec.groupBy = "none";
  if (/순이익|이익|profit|\bnet\b/.test(s)) spec.type = "net";
  else if (/비용|지출|경비|expense|spend|cost/.test(s)) spec.type = "expense";
  else if (/매출|수입|수익|revenue|sales|income|\bmake\b|\bmade\b|earn/.test(s)) spec.type = "revenue";
  if (/평균|average|avg/.test(s)) spec.agg = "avg"; if (/몇 건|건수|how many|count/.test(s)) spec.agg = "count";
  let m;
  if ((m = s.match(/([1-4])\s*분기|q([1-4])/))) { const qn = +(m[1] || m[2]); spec.from = `${year}-${pad(qn * 3 - 2)}`; spec.to = `${year}-${pad(qn * 3)}`; }
  if (/상반기|first half|\bh1\b/.test(s)) { spec.from = `${year}-01`; spec.to = `${year}-06`; }
  if (/하반기|second half|\bh2\b/.test(s)) { spec.from = `${year}-07`; spec.to = `${year}-12`; }
  spec.categories = uniq("category").filter((c) => c !== "-" && s.includes(c.toLowerCase()));
  if (spec.groupBy !== "dept") spec.depts = uniq("dept").filter((d) => d !== "-" && !spec.categories.some((c) => c.toLowerCase().includes(d.toLowerCase())) && s.includes(d.toLowerCase()));
  if ((m = s.match(/(\d+)\s*(개|곳|위|가지)|top\s*(\d+)/))) spec.limit = +(m[1] || m[3]);
  if (spec.groupBy === "month") { spec.sort = "chrono"; spec.chart = "line"; }
  if (spec.groupBy === "none") spec.chart = "number";
  return spec;
}
function templAnswer(spec, res) {
  const ko = state.lang === "ko"; const it = res.items; const v = (x) => (res.agg === "count" ? x.toLocaleString(locale()) + (ko ? "건" : "") : fmt(x));
  if (!it.length) return t("noData");
  if (spec.chart === "number" || spec.groupBy === "none") return ko ? `${spec.title} → ${v(res.total)} (거래 ${res.n}건 기준)` : `${spec.title} → ${v(res.total)} (based on ${res.n} transactions)`;
  if (spec.groupBy === "month") { const hi = [...it].sort((a, b) => b.value - a.value)[0], lo = [...it].sort((a, b) => a.value - b.value)[0]; return ko ? `최고는 ${mLong(hi.key)} ${v(hi.value)}, 최저는 ${mLong(lo.key)} ${v(lo.value)}입니다. 기간 합계는 ${v(res.total)}입니다.` : `Highest: ${mLong(hi.key)} at ${v(hi.value)}; lowest: ${mLong(lo.key)} at ${v(lo.value)}. Period total: ${v(res.total)}.`; }
  const top = it[0]; return ko ? `1위는 ${top.key}(${v(top.value)}, 비중 ${pct(top.value, res.total)}%)입니다. 표시된 ${it.length}개 항목을 포함한 전체 합계는 ${v(res.total)}입니다.` : `${top.key} leads with ${v(top.value)} (${pct(top.value, res.total)}% share). Overall total: ${v(res.total)}.`;
}
async function ask(q) {
  q = q.trim(); if (!q) return; if (!state.data.length) return toast(t("needData"));
  $("#askIn").value = q; const box = $("#answer");
  if (!state.key) { const spec = localSpec(q); renderAnswer(spec, compute(spec), templAnswer(spec, compute(spec)), false); return; }
  box.innerHTML = `<p class="muted">${t("thinking")}</p>`;
  try {
    const ms = months();
    const spec = await gemini(`사용자의 재무 질문을 아래 장부에 대한 JSON 쿼리 스펙으로 변환하세요. 계산은 하지 마세요.
- 기간: ${ms[0]} ~ ${ms[ms.length - 1]} (분기·상반기 등은 이 연도 기준 YYYY-MM으로)
- 계정 목록: ${JSON.stringify(uniq("category"))}
- 부서 목록: ${JSON.stringify(uniq("dept"))}
- type: revenue=매출/수입, expense=비용/지출, net=순이익(매출−비용), all=전체
- 추이·월별은 groupBy=month, sort=chrono, chart=line / 단일 합계 질문은 groupBy=none, chart=number / 순위는 desc + limit
- title은 ${t("lang")}로
질문: ${q}`, SPEC_SCHEMA, 0);
    const res = compute(spec);
    renderAnswer(spec, res, t("thinking"), true);
    const slim = { title: spec.title, agg: res.agg, total: Math.round(res.total), transactions: res.n, rows: res.items.slice(0, 15).map((d) => ({ key: d.key, value: Math.round(d.value) })) };
    const text = await gemini(`질문: ${q}\n계산 결과(JSON, 통화 ${state.currency}): ${JSON.stringify(slim)}\n이 결과만 근거로 ${t("lang")}로 2~3문장 답하세요. 결과에 없는 숫자는 만들지 말고, 의미 있는 패턴이나 다음에 확인할 점을 한 가지 덧붙이세요. 마크다운 금지.`, null, 0.3);
    $("#ansText").textContent = text.trim();
  } catch (e) { box.innerHTML = `<p class="err">${t("fail")}: ${esc(e.message)}</p>`; }
}
function renderAnswer(spec, res, text, ai) {
  const v = (x) => (res.agg === "count" ? x.toLocaleString(locale()) : fmt(x));
  const chart = spec.chart === "number" ? `<div class="bignum">${v(res.total)}<small>${state.lang === "ko" ? `거래 ${res.n}건` : `${res.n} transactions`}</small></div>`
    : spec.chart === "line" ? lineSVG(res.items) : spec.chart === "table" ? "" : hbars(res.items, { top: 12 });
  const table = spec.chart === "number" ? "" : `<div class="tablewrap"><table><thead><tr><th>${t("key")}</th><th class="r">${t("value")}</th><th class="r">${t("share")}</th><th class="r">${t("count")}</th></tr></thead><tbody>${res.items.map((d) => `<tr><td>${/^\d{4}-\d{2}$/.test(d.key) ? mLong(d.key) : esc(d.key)}</td><td class="r">${v(d.value)}</td><td class="r">${pct(d.value, res.total)}%</td><td class="r">${d.n}</td></tr>`).join("")}</tbody></table></div>`;
  $("#answer").innerHTML = `<div class="ans"><h4>${esc(spec.title)}</h4><p id="ansText" class="ansText">${esc(text)}</p>${chart}${table}
  <details ${ai ? "" : "open"}><summary>${ai ? t("spec") : t("localSpec")}</summary><pre>${esc(JSON.stringify(spec, null, 2))}</pre></details></div>`;
}

/* ---------- 렌더링 ---------- */
function render() {
  document.documentElement.lang = state.lang;
  document.querySelectorAll("[data-i18n]").forEach((el) => { el.innerHTML = t(el.dataset.i18n); });
  document.querySelectorAll("[data-ph]").forEach((el) => { el.placeholder = t(el.dataset.ph); });
  $("#langBtn").textContent = state.lang === "ko" ? "EN" : "한국어";
  const has = !!state.raw;
  $("#mapCard").hidden = !has; $("#drop").classList.toggle("compact", has);
  if (has) {
    const opts = (sel) => `<option value="-1">${t("none")}</option>` + state.raw.headers.map((h, i) => `<option value="${i}" ${sel === i ? "selected" : ""}>${esc(h)}</option>`).join("");
    $("#mapGrid").innerHTML = FIELDS.map((f) => `<label class="lbl"><span>${t("f_" + f)}</span><select data-field="${f}">${opts(state.map[f] ?? -1)}</select></label>`).join("") +
      `<label class="lbl"><span>${t("currency")}</span><select id="curSel">${["KRW", "USD", "EUR", "JPY", "NONE"].map((c) => `<option ${c === state.currency ? "selected" : ""}>${c}</option>`).join("")}</select></label>`;
    const ms = months();
    $("#dsInfo").textContent = `${state.source === "demo" ? t("demoName") : state.source} · ${state.data.length.toLocaleString(locale())} ${t("rows")}${ms.length ? ` · ${ms[0]} ~ ${ms[ms.length - 1]}` : ""}`;
  }
  const S = stats();
  $("#kpis").innerHTML = [[t("revenue"), fmtS(S.revenue)], [t("expense"), fmtS(S.expense)], [t("net"), fmtS(S.net), S.net < 0 ? "neg" : "pos"], [t("margin"), S.margin + "%"]]
    .map(([k, v, c]) => `<div class="kpi ${c || ""}"><span>${k}</span><b>${v}</b></div>`).join("");
  $("#trendChart").innerHTML = trendSVG(S);
  $("#mixChart").innerHTML = donut(compute({ groupBy: "category", type: "expense" }).items);
  document.querySelectorAll(".tabs button").forEach((b) => b.classList.toggle("on", b.dataset.tab === state.tab));
  document.querySelectorAll(".tab").forEach((s) => { s.hidden = s.id !== "tab-" + state.tab; });
  renderStory(); renderExplore();
  $("#chips").innerHTML = t("qs").map((q) => `<button class="chip" type="button">${esc(q)}</button>`).join("");
}
function renderExplore() {
  const ms = months(); const ex = state.ex;
  const sel = (id, list, cur, lab) => { $(id).innerHTML = list.map((v) => `<option value="${v}" ${v === cur ? "selected" : ""}>${lab(v)}</option>`).join(""); };
  sel("#exGroup", ["category", "dept", "month", "type"], ex.group, (v) => t("g_" + v));
  sel("#exType", ["expense", "revenue", "net", "all"], ex.type, (v) => t("m_" + v));
  sel("#exFrom", ms, ex.from, mLong); sel("#exTo", ms, ex.to, mLong);
  const res = compute({ groupBy: ex.group, type: ex.type, from: ex.from, to: ex.to });
  $("#exBars").innerHTML = ex.group === "month" ? lineSVG(res.items, { h: 260 }) : hbars(res.items, { top: 12 });
  $("#exTable").innerHTML = `<thead><tr><th>${t("key")}</th><th class="r">${t("value")}</th><th class="r">${t("share")}</th><th class="r">${t("count")}</th></tr></thead><tbody>` +
    (res.items.map((d) => `<tr><td>${ex.group === "month" ? mLong(d.key) : esc(d.key)}</td><td class="r">${fmt(d.value)}</td><td class="r">${pct(d.value, res.total)}%</td><td class="r">${d.n}</td></tr>`).join("") || `<tr><td class="muted">${t("noData")}</td></tr>`) +
    `<tr class="sum"><td>${t("total")}</td><td class="r">${fmt(res.total)}</td><td></td><td class="r">${res.n}</td></tr></tbody>`;
  const q = ex.q.toLowerCase();
  const rows = state.data.filter((r) => r.month >= ex.from && r.month <= ex.to && (!q || `${r.memo} ${r.category} ${r.dept}`.toLowerCase().includes(q))).reverse();
  const shown = rows.slice(0, 120);
  $("#ledger").innerHTML = `<thead><tr><th>${t("date")}</th><th>${t("category")}</th><th>${t("dept")}</th><th>${t("type")}</th><th>${t("memo")}</th><th class="r">${t("amount")}</th></tr></thead><tbody>` +
    (shown.map((r) => `<tr><td>${r.date}</td><td><b>${esc(r.category)}</b></td><td>${esc(r.dept)}</td><td><span class="tag ${r.type}">${t("types")[r.type]}</span></td><td class="memo">${esc(r.memo)}</td><td class="r ${r.type}">${r.type === "expense" ? "−" : "+"}${fmt(r.amount)}</td></tr>`).join("") || `<tr><td class="muted">${t("noData")}</td></tr>`) +
    (rows.length > shown.length ? `<tr><td colspan="6" class="muted">${t("more", { n: rows.length - shown.length })}</td></tr>` : "") + "</tbody>";
}

/* ---------- 샘플 장부: 가상의 커피 로스터리 '솔밭 로스터리' 2026 ---------- */
function demoRows() {
  let seed = 20261222; const rnd = () => ((seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648);
  const C = I18N[state.lang].cats, Dp = I18N[state.lang].depts, ko = state.lang === "ko";
  const H = ko ? ["거래일", "계정", "부서", "구분", "금액", "적요"] : ["Date", "Account", "Department", "Type", "Amount", "Memo"];
  const rows = []; const Y = 2026;
  const add = (m, day, cat, dept, type, amt, memo) => rows.push([`${Y}-${pad(m)}-${pad(day)}`, C[cat], Dp[dept], ko ? (type === "r" ? "수입" : "지출") : type === "r" ? "Income" : "Expense", Math.round(amt / 1000) * 1000, memo]);
  const season = [0.86, 0.82, 0.95, 1.0, 1.05, 1.12, 1.18, 1.15, 1.0, 0.98, 1.03, 1.26];
  const online = [600, 640, 610, 650, 700, 680, 720, 760, 980, 1450, 1980, 2850];
  const mkt = [260, 240, 280, 250, 300, 270, 260, 380, 1800, 920, 720, 650];
  const n = (x) => x * (0.92 + rnd() * 0.16) * 10000; // 만 원 → 원, ±8%
  for (let m = 1; m <= 12; m++) {
    const mm = ko ? `${m}월` : MON_EN[m - 1];
    const cafe = 3700 * season[m - 1], whole = 2500 * (1 + 0.018 * (m - 1)) * (m === 12 ? 1.2 : 1);
    for (let w = 0; w < 4; w++) add(m, 6 + w * 7, "cafe", "cafe", "r", n(cafe / 4), ko ? `${mm} ${w + 1}주차 POS 정산` : `${mm} week ${w + 1} POS settlement`);
    add(m, 10, "wholesale", "roast", "r", n(whole * 0.55), ko ? "도매 거래처 A 원두 납품" : "Wholesale client A beans");
    add(m, 25, "wholesale", "roast", "r", n(whole * 0.45), ko ? "도매 거래처 B·C 원두 납품" : "Wholesale clients B·C beans");
    add(m, 15, "online", "online", "r", n(online[m - 1] * 0.45), ko ? "온라인 스토어 상반월 정산" : "Online store mid-month payout");
    add(m, 28, "online", "online", "r", n(online[m - 1] * 0.55), ko ? "온라인 스토어 하반월 정산" : "Online store end-month payout");
    add(m, 20, "class", "cafe", "r", n(m % 3 === 0 ? 320 : 180), ko ? "핸드드립 클래스 수강료" : "Pour-over class fees");
    const beanBase = (whole + online[m - 1] + cafe * 0.25) * 0.31;
    add(m, 3, "bean", "roast", "e", n(beanBase * 0.6), ko ? "생두 수입 — 에티오피아·콜롬비아" : "Green coffee import — Ethiopia, Colombia");
    add(m, 17, "bean", "roast", "e", n(beanBase * 0.4), ko ? "생두 추가 매입" : "Additional green coffee");
    const hire = m >= 7 ? 1.1 : 1;
    add(m, 25, "payroll", "cafe", "e", n(1150 * hire), ko ? "카페 바리스타 급여" : "Cafe barista payroll");
    add(m, 25, "payroll", "roast", "e", n(680), ko ? "로스터 급여" : "Roaster payroll");
    add(m, 25, "payroll", "hq", "e", n(520), ko ? "본사 관리 급여" : "HQ admin payroll");
    if (m >= 9) add(m, 25, "payroll", "online", "e", n(260), ko ? "온라인 MD 급여(9월 채용)" : "Online merchandiser payroll (hired Sep)");
    add(m, 1, "rent", "hq", "e", 6500000, ko ? "매장·로스팅룸 월세" : "Store & roastery rent");
    add(m, 12, "mkt", "online", "e", n(mkt[m - 1]), m === 9 ? (ko ? "가을 온라인 런칭 캠페인" : "Autumn online launch campaign") : ko ? "SNS 광고·인플루언서" : "Social ads & creators");
    add(m, 22, "ship", "online", "e", n((online[m - 1] + whole) * 0.075), ko ? "택배·화물 운송비" : "Parcel & freight");
    add(m, 8, "equip", "roast", "e", m === 4 ? 48000000 : n(70), m === 4 ? (ko ? "12kg 로스터기 교체 구매" : "New 12kg roaster purchase") : ko ? "그라인더·머신 정기 점검" : "Grinder & machine service");
    add(m, 18, "util", "hq", "e", n([1, 2, 12].includes(m) ? 260 : [7, 8].includes(m) ? 240 : 185), ko ? "전기·가스·수도" : "Power, gas & water");
    add(m, 5, "sw", "hq", "e", 450000, ko ? "POS·회계·쇼핑몰 구독" : "POS, accounting & store SaaS");
  }
  rows.sort((a, b) => a[0].localeCompare(b[0]));
  return [H, ...rows];
}
function demo() {
  const rows = demoRows(); loadRows(rows, "demo"); state.currency = "KRW";
  state.story = templateStory(); persist(); render(); toast(t("demoLoaded", { n: rows.length - 1 }));
}
function toCSV(rows) { const q = (v) => `"${String(v ?? "").replace(/"/g, '""')}"`; return "\uFEFF" + rows.map((r) => r.map(q).join(",")).join("\n"); }
function download(name, text, type) { const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([text], { type })); a.download = name; a.click(); }

/* ---------- 이벤트 ---------- */
function openKey() { $("#keyIn").value = state.key; $("#modelIn").value = state.model; $("#keyDlg").showModal(); }
$("#keyBtn").onclick = openKey;
$("#keySave").onclick = () => {
  state.key = $("#keyIn").value.trim(); state.model = $("#modelIn").value.trim() || "gemini-2.5-flash";
  localStorage.setItem(LS + "key", state.key); localStorage.setItem(LS + "model", state.model); toast(t("saved"));
};
$("#langBtn").onclick = () => {
  state.lang = state.lang === "ko" ? "en" : "ko"; localStorage.setItem(LS + "lang", state.lang);
  if (state.source === "demo") { const keepAI = state.story?.ai; loadRows(demoRows(), "demo"); if (!keepAI) state.story = templateStory(); persist(); }
  else if (state.story && !state.story.ai) { state.story = templateStory(); persist(); }
  $("#answer").innerHTML = ""; render();
};
$("#pickBtn").onclick = (e) => { e.stopPropagation(); $("#file").click(); };
$("#demoBtn").onclick = (e) => { e.stopPropagation(); demo(); };
$("#sampleBtn").onclick = (e) => { e.stopPropagation(); download("sample_ledger.csv", toCSV(demoRows()), "text/csv"); };
$("#pasteBtn").onclick = (e) => { e.stopPropagation(); $("#pasteBox").hidden = !$("#pasteBox").hidden; if (!$("#pasteBox").hidden) $("#pasteIn").focus(); };
$("#pasteBox").addEventListener("click", (e) => e.stopPropagation());
$("#pasteGo").onclick = () => { const v = $("#pasteIn").value; if (v.trim()) { loadRows(parseDelimited(v), state.lang === "ko" ? "붙여넣은 시트" : "Pasted sheet"); $("#pasteBox").hidden = true; } };
$("#file").onchange = (e) => { const f = e.target.files[0]; if (f) readFile(f).catch((err) => toast(`${t("fail")}: ${err.message}`)); e.target.value = ""; };
const drop = $("#drop");
drop.addEventListener("click", (e) => { if (e.target === drop || (e.target.closest(".dropIn") && !e.target.closest("button"))) $("#file").click(); });
["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
drop.addEventListener("drop", (e) => { const f = e.dataTransfer.files[0]; if (f) readFile(f).catch((err) => toast(`${t("fail")}: ${err.message}`)); });
$("#mapGrid").addEventListener("change", (e) => {
  if (e.target.id === "curSel") { state.currency = e.target.value; persist(); render(); return; }
  const f = e.target.dataset.field; if (f) { state.map[f] = +e.target.value; state.story = null; rebuild(); }
});
document.querySelector(".tabs").addEventListener("click", (e) => { const b = e.target.closest("button"); if (b) { state.tab = b.dataset.tab; render(); } });
$("#storyBtn").onclick = genStory;
const exSet = (k) => (e) => { state.ex[k] = e.target.value; if (state.ex.from > state.ex.to) state.ex[k === "from" ? "to" : "from"] = e.target.value; renderExplore(); };
$("#exGroup").onchange = exSet("group"); $("#exType").onchange = exSet("type"); $("#exFrom").onchange = exSet("from"); $("#exTo").onchange = exSet("to");
$("#exSearch").oninput = (e) => { state.ex.q = e.target.value; renderExplore(); };
$("#csvBtn").onclick = () => download("ledger_normalized.csv", toCSV([["date", "account", "dept", "type", "amount", "memo"], ...state.data.map((r) => [r.date, r.category, r.dept, r.type, r.amount, r.memo])]), "text/csv");
$("#askForm").onsubmit = (e) => { e.preventDefault(); ask($("#askIn").value); };
$("#chips").addEventListener("click", (e) => { const b = e.target.closest(".chip"); if (b) ask(b.textContent); });

if (state.raw) state.data = normalize();
if (params.has("demo") && (!state.raw || state.source === "demo")) demo(); else rebuild();
if (params.get("q")) ask(params.get("q"));
