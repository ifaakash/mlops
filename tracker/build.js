// Generates tracker.pptx from tracker.json.  Usage: npm run build
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("./lib/apply_theme.js");

const data = JSON.parse(fs.readFileSync(path.join(__dirname, "tracker.json"), "utf8"));
const OUT = path.join(__dirname, "tracker.pptx");

// ---------- Theme ----------
const THEME = {
  name: "MLOps Tracker",
  headFontFace: "Calibri",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "0F172A", lt1: "FFFFFF", dk2: "1E293B", lt2: "F1F5F9",
    accent1: "0D9488", // teal: brand
    accent2: "D97706", // amber: in progress
    accent3: "16A34A", // green: done
    accent4: "94A3B8", // slate: to do
    accent5: "4F46E5", // indigo: highlights
    accent6: "0284C7", // sky
    hlink: "0D9488", folHlink: "4F46E5",
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625 in
pres.title = data.meta.title;
pres.author = data.meta.owner;
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;
const S = pres.shapes;

// ---------- Data helpers ----------
const STATUS = {
  todo: { label: "TO DO", color: C.accent4 },
  doing: { label: "IN PROGRESS", color: C.accent2 },
  done: { label: "DONE", color: C.accent3 },
};
const TRACK_NAME = Object.fromEntries(data.tracks.map((t) => [t.id, t.name]));
const allPhaseTasks = data.phases.flatMap((p) => p.tasks.map((t) => ({ ...t, phase: p.id })));
const taskById = Object.fromEntries(allPhaseTasks.map((t) => [t.id, t]));
const weekItems = data.weeks.flatMap((w) =>
  w.days.flatMap((d) => [
    { ...d.drill, track: "linuxnet", week: w.id, day: d.day },
    { ...d.bite, track: "bite", week: w.id, day: d.day },
  ])
);
const sdItems = data.systemDesign.exercises.map((e) => ({ ...e, track: "sysdesign" }));
const everything = [...allPhaseTasks, ...weekItems, ...sdItems];
const required = everything.filter((t) => !t.optional);
const count = (list, s) => list.filter((t) => t.status === s).length;

function phaseStatus(p) {
  const req = p.tasks.filter((t) => !t.optional);
  if (req.length && req.every((t) => t.status === "done")) return "done";
  if (p.id === data.meta.currentPhase || req.some((t) => t.status !== "todo")) return "doing";
  return "todo";
}
const cleanTitle = (t) => t.replace(/^Side quest:\s*/, "");
// Rough line count for wrapped text: chars per line from box width and font size
const lines = (text, wIn, pt) => Math.max(1, Math.ceil(text.length / Math.floor((wIn * 72) / (pt * 0.42))));
const LINE = (pt) => (pt * 1.2) / 72;

// ---------- Layouts ----------
const FOOTER = `${data.meta.title}  ·  updated ${data.meta.updated}`;
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: THEME.colors.dk2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.9, w: 8.8, h: 0.9, fontSize: 40, bold: true, color: C.background1, align: "left", valign: "middle", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 1.8, w: 8.8, h: 0.5, fontSize: 14, color: C.accent4, align: "left", valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: THEME.colors.lt1 },
  margin: [0.5, 0.5, 0.5, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9, h: 0.6, fontSize: 28, bold: true, color: C.text1, align: "left", valign: "middle", margin: 0 }, text: "" } },
    { text: { text: FOOTER, options: { x: 0.5, y: 5.2, w: 6, h: 0.25, fontSize: 9, color: C.accent4, margin: 0 } } },
  ],
  slideNumber: { x: 9.1, y: 5.2, w: 0.4, h: 0.25, fontSize: 9, color: C.accent4, align: "right" },
});

// ---------- Drawing helpers ----------
function card(slide, x, y, w, h, fill = C.background2, transparency = 0) {
  slide.addShape(S.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill, transparency }, line: { type: "none" } });
}
function dot(slide, x, y, d, status) {
  slide.addShape(S.OVAL, { x, y, w: d, h: d, fill: { color: STATUS[status].color }, line: { type: "none" } });
}
function text(slide, t, opts) {
  slide.addText(t, { isTextBox: true, margin: 0, color: C.text1, fontSize: 12, valign: "top", ...opts });
}
function title(slide, t) {
  slide.addText(t, { placeholder: "title" });
}
function legend(slide, x, y) {
  ["todo", "doing", "done"].forEach((s, i) => {
    dot(slide, x + i * 1.25, y + 0.04, 0.14, s);
    text(slide, STATUS[s].label, { x: x + i * 1.25 + 0.2, y, w: 1.0, h: 0.22, fontSize: 10, color: C.text2, valign: "middle" });
  });
}
function statusTint(status) {
  return status === "todo" ? { fill: C.background2, transparency: 0 } : { fill: STATUS[status].color, transparency: 85 };
}

// ---------- Slide 1: Title ----------
pres.addSection({ title: "Overview" });
{
  const s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Overview" });
  s.addText(data.meta.title, { placeholder: "title" });
  s.addText(data.meta.subtitle, { placeholder: "body" });
  const pct = Math.round((100 * count(required, "done")) / required.length);
  const tiles = [
    { big: `${pct}%`, small: "overall progress", color: C.accent1 },
    { big: String(count(required, "done")), small: "done", color: C.accent3 },
    { big: String(count(required, "doing")), small: "in progress", color: C.accent2 },
    { big: String(count(required, "todo")), small: "to do", color: C.accent4 },
  ];
  tiles.forEach((t, i) => {
    const x = 0.6 + i * 2.25;
    card(s, x, 2.65, 2.05, 1.35, C.background1, 92);
    text(s, t.big, { x: x + 0.2, y: 2.75, w: 1.7, h: 0.75, fontSize: 40, bold: true, color: t.color, valign: "middle" });
    text(s, t.small, { x: x + 0.2, y: 3.5, w: 1.7, h: 0.3, fontSize: 12, color: C.background1 });
  });
  const phase = data.phases.find((p) => p.id === data.meta.currentPhase);
  const week = data.weeks.find((w) => w.id === data.meta.currentWeek);
  text(s, [
    { text: "Now:  ", options: { bold: true, color: C.accent1 } },
    { text: `${phase.id} ${phase.name}  ·  ${week ? week.dates : phase.window}`, options: { color: C.background1 } },
  ], { x: 0.6, y: 4.35, w: 8.8, h: 0.35, fontSize: 14 });
  text(s, `Updated ${data.meta.updated}  ·  ${data.meta.owner}`, { x: 0.6, y: 4.75, w: 8.8, h: 0.3, fontSize: 11, color: C.accent4 });
}

// ---------- Slide 2: North Star + tracks ----------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Overview" });
  title(s, "North Star and the six tracks");
  card(s, 0.5, 1.1, 4.2, 2.2, C.accent1, 88);
  text(s, "THE END GOAL", { x: 0.75, y: 1.3, w: 3.7, h: 0.25, fontSize: 10, bold: true, color: C.accent1 });
  text(s, data.meta.northStar, { x: 0.75, y: 1.6, w: 3.7, h: 1.6, fontSize: 13, italic: true });
  text(s, "DAILY RHYTHM (~2 HRS)", { x: 0.5, y: 3.5, w: 4.2, h: 0.25, fontSize: 10, bold: true, color: C.text2 });
  data.meta.rhythm.forEach((r, i) => {
    const x = 0.5 + i * 1.43;
    card(s, x, 3.8, 1.34, 1.2);
    text(s, r.block, { x: x + 0.12, y: 3.9, w: 1.1, h: 0.25, fontSize: 12, bold: true });
    text(s, r.time, { x: x + 0.12, y: 4.15, w: 1.1, h: 0.22, fontSize: 10, bold: true, color: C.accent1 });
    text(s, r.what, { x: x + 0.12, y: 4.4, w: 1.14, h: 0.55, fontSize: 9, color: C.text2 });
  });
  data.tracks.forEach((t, i) => {
    const x = 5.0 + (i % 2) * 2.27, y = 1.1 + Math.floor(i / 2) * 1.32;
    const items = required.filter((it) => it.track === t.id);
    card(s, x, y, 2.17, 1.2);
    text(s, t.name, { x: x + 0.15, y: y + 0.12, w: 1.9, h: 0.28, fontSize: 13, bold: true });
    text(s, t.desc, { x: x + 0.15, y: y + 0.42, w: 1.9, h: 0.4, fontSize: 10, color: C.text2 });
    text(s, `${count(items, "done")} / ${items.length} done`, { x: x + 0.15, y: y + 0.86, w: 1.9, h: 0.22, fontSize: 10, bold: true, color: C.accent1 });
  });
}

// ---------- Slide 3: Phase roadmap ----------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Overview" });
  title(s, "Phase roadmap");
  const n = data.phases.length, x0 = 0.5, span = 9 / n, lineY = 1.75;
  s.addShape(S.LINE, { x: x0 + span / 2, y: lineY, w: span * (n - 1), h: 0, line: { color: C.accent4, width: 1.5 } });
  data.phases.forEach((p, i) => {
    const st = phaseStatus(p), cx = x0 + span * i + span / 2, d = p.id === data.meta.currentPhase ? 0.72 : 0.58;
    if (p.id === data.meta.currentPhase) {
      s.addShape(S.OVAL, { x: cx - 0.46, y: lineY - 0.46, w: 0.92, h: 0.92, fill: { color: STATUS[st].color, transparency: 80 }, line: { type: "none" } });
    }
    s.addShape(S.OVAL, { x: cx - d / 2, y: lineY - d / 2, w: d, h: d, fill: { color: STATUS[st].color }, line: { type: "none" } });
    text(s, p.id, { x: cx - d / 2, y: lineY - d / 2, w: d, h: d, fontSize: 13, bold: true, color: C.background1, align: "center", valign: "middle" });
    const req = p.tasks.filter((t) => !t.optional);
    text(s, p.name, { x: cx - span / 2 + 0.05, y: 2.35, w: span - 0.1, h: 0.55, fontSize: 11, bold: true, align: "center" });
    text(s, p.window, { x: cx - span / 2 + 0.05, y: 2.9, w: span - 0.1, h: 0.4, fontSize: 9, color: C.text2, align: "center" });
    text(s, `${count(req, "done")}/${req.length}`, { x: cx - span / 2 + 0.05, y: 3.3, w: span - 0.1, h: 0.25, fontSize: 10, bold: true, color: STATUS[st].color, align: "center" });
  });
  const cur = data.phases.find((p) => p.id === data.meta.currentPhase);
  card(s, 0.5, 3.85, 9, 1.1, C.accent1, 88);
  text(s, `NOW: ${cur.id} ${cur.name.toUpperCase()}`, { x: 0.75, y: 3.97, w: 8.5, h: 0.28, fontSize: 11, bold: true, color: C.accent1 });
  text(s, cur.goal, { x: 0.75, y: 4.28, w: 8.5, h: 0.6, fontSize: 14 });
  legend(s, 6.0, 0.48);
}

// ---------- Slide 4: Kanban ----------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Overview" });
  title(s, "Kanban board");
  const curWeek = data.weeks.find((w) => w.id === data.meta.currentWeek);
  const weekOrder = curWeek
    ? curWeek.days.flatMap((d) => [taskById[d.main], { ...d.drill, track: "linuxnet" }, { ...d.bite, track: "bite" }]).filter(Boolean)
    : [];
  const phaseTodos = allPhaseTasks.filter((t) => t.phase === data.meta.currentPhase && !t.optional);
  const seen = new Set();
  const todo = [...weekOrder, ...phaseTodos].filter((t) => t.status === "todo" && !seen.has(t.id) && seen.add(t.id));
  const doing = everything.filter((t) => t.status === "doing");
  const done = everything.filter((t) => t.status === "done").sort((a, b) => (b.done_on || "").localeCompare(a.done_on || ""));
  const cols = [["todo", todo], ["doing", doing], ["done", done]];
  const MAX = 5;
  cols.forEach(([st, items], i) => {
    const x = 0.5 + i * 3.05, w = 2.9;
    card(s, x, 1.05, w, 0.4, STATUS[st].color, 80);
    dot(s, x + 0.15, 1.18, 0.14, st);
    text(s, STATUS[st].label, { x: x + 0.38, y: 1.05, w: 1.8, h: 0.4, fontSize: 12, bold: true, valign: "middle" });
    text(s, String(items.length), { x: x + w - 0.6, y: 1.05, w: 0.45, h: 0.4, fontSize: 12, bold: true, align: "right", valign: "middle", color: C.text2 });
    items.slice(0, MAX).forEach((t, j) => {
      const y = 1.55 + j * 0.64;
      card(s, x, y, w, 0.56);
      text(s, `${t.id}  ·  ${(TRACK_NAME[t.track] || "").toUpperCase()}`, { x: x + 0.12, y: y + 0.05, w: w - 0.24, h: 0.18, fontSize: 8, bold: true, color: C.text2 });
      text(s, cleanTitle(t.title), { x: x + 0.12, y: y + 0.23, w: w - 0.24, h: 0.3, fontSize: 10, fit: "shrink" });
    });
    if (items.length > MAX) {
      text(s, `+${items.length - MAX} more`, { x, y: 1.55 + MAX * 0.64, w, h: 0.22, fontSize: 10, color: C.text2, align: "center" });
    }
  });
}

// ---------- Slides 5-6: Week grids ----------
pres.addSection({ title: "Weeks" });
function weekSlide(week, heading) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Weeks" });
  title(s, heading);
  text(s, [
    { text: week.title.replace(/^Week \d+:\s*/, ""), options: { bold: true, breakLine: true } },
    { text: week.dates, options: { color: C.text2 } },
  ], { x: 5.0, y: 0.32, w: 4.5, h: 0.56, fontSize: 11, align: "right", valign: "middle" });
  const labelW = 0.75, colW = (9 - labelW) / 7, gap = 0.06;
  const rows = [
    { key: "main", label: "Main", y: 1.5, h: 1.42 },
    { key: "drill", label: "Drill", y: 3.0, h: 1.0 },
    { key: "bite", label: "Bite", y: 4.08, h: 1.0 },
  ];
  rows.forEach((r) => text(s, r.label, { x: 0.5, y: r.y + 0.08, w: labelW - 0.1, h: 0.3, fontSize: 11, bold: true, color: C.text2 }));
  week.days.forEach((d, i) => {
    const x = 0.5 + labelW + i * colW;
    text(s, [{ text: d.day, options: { bold: true, breakLine: true } }, { text: d.date, options: { fontSize: 9, color: C.text2 } }],
      { x, y: 0.98, w: colW - gap, h: 0.46, fontSize: 12, align: "center" });
    rows.forEach((r) => {
      const item = r.key === "main" ? taskById[d.main] : d[r.key];
      if (!item) return;
      const tint = statusTint(item.status);
      card(s, x, r.y, colW - gap, r.h, tint.fill, tint.transparency);
      dot(s, x + 0.08, r.y + 0.09, 0.12, item.status);
      text(s, cleanTitle(item.title), { x: x + 0.08, y: r.y + 0.27, w: colW - gap - 0.14, h: r.h - 0.32, fontSize: 9 });
    });
  });
}
const wIdx = data.weeks.findIndex((w) => w.id === data.meta.currentWeek);
if (wIdx >= 0) weekSlide(data.weeks[wIdx], "This week");
if (wIdx >= 0 && data.weeks[wIdx + 1]) weekSlide(data.weeks[wIdx + 1], "Next week");

// ---------- Slides 7+: one per phase ----------
pres.addSection({ title: "Phases" });
data.phases.forEach((p) => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phases" });
  const st = phaseStatus(p);
  title(s, `${p.id}  ${p.name}`);

  // Left: goal, progress, learn chips
  const req = p.tasks.filter((t) => !t.optional);
  text(s, "GOAL", { x: 0.5, y: 1.05, w: 3.6, h: 0.22, fontSize: 10, bold: true, color: C.accent1 });
  text(s, p.goal, { x: 0.5, y: 1.3, w: 3.6, h: 1.0, fontSize: 14 });
  text(s, `${count(req, "done")}/${req.length}`, { x: 0.5, y: 2.35, w: 1.6, h: 0.6, fontSize: 36, bold: true, color: C.accent1, valign: "middle" });
  text(s, "core tasks done", { x: 0.5, y: 2.95, w: 1.8, h: 0.22, fontSize: 10, color: C.text2 });
  card(s, 2.1, 2.45, 2.0, 0.62, STATUS[st].color, 80);
  dot(s, 2.22, 2.57, 0.14, st);
  text(s, [
    { text: STATUS[st].label, options: { bold: true, breakLine: true } },
    { text: p.window, options: { color: C.text2 } },
  ], { x: 2.44, y: 2.5, w: 1.6, h: 0.52, fontSize: 9, valign: "middle" });
  text(s, "YOU'LL LEARN", { x: 0.5, y: 3.35, w: 3.6, h: 0.22, fontSize: 10, bold: true, color: C.accent1 });
  let cx = 0.5, cy = 3.65;
  p.learn.forEach((l) => {
    const w = Math.min(3.6, l.length * 0.075 + 0.3);
    if (cx + w > 4.1) { cx = 0.5; cy += 0.38; }
    card(s, cx, cy, w, 0.3, C.accent1, 85);
    text(s, l, { x: cx, y: cy, w, h: 0.3, fontSize: 10, align: "center", valign: "middle" });
    cx += w + 0.08;
  });

  // Right: task list
  let y = 1.05;
  const listX = 4.5, listW = 5.0, tagW = 0.95, bottom = 5.05;
  // Drop to 10pt with tighter gaps when the list would run past the footer
  const listHeight = (pt, gap) => 0.3 * 2 + 0.16 + p.tasks.reduce((h, t) => h + lines(cleanTitle(t.title), listW - tagW - 0.3, pt) * LINE(pt) + gap, 0);
  const [pt, gap] = listHeight(11, 0.09) <= bottom - y ? [11, 0.09] : [10, 0.05];
  const section = (label, tasks) => {
    if (!tasks.length) return;
    text(s, label, { x: listX, y, w: listW, h: 0.24, fontSize: 10, bold: true, color: C.text2 });
    y += 0.3;
    tasks.forEach((t) => {
      const t2 = cleanTitle(t.title), h = lines(t2, listW - tagW - 0.3, pt) * LINE(pt);
      dot(s, listX, y + 0.035, 0.13, t.status);
      text(s, t2, { x: listX + 0.22, y, w: listW - tagW - 0.27, h: h + 0.02, fontSize: pt });
      text(s, (TRACK_NAME[t.track] || "").toUpperCase(), { x: listX + listW - tagW, y: y + 0.01, w: tagW, h: 0.2, fontSize: 8, bold: true, color: C.text2, align: "right" });
      y += h + gap;
    });
    y += 0.08;
  };
  section("CORE TASKS", req);
  section("DEVOPS SIDE QUESTS (OPTIONAL)", p.tasks.filter((t) => t.optional));
});

// ---------- Track slides ----------
pres.addSection({ title: "Tracks" });
function dailyTrackSlide(heading, key, note) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Tracks" });
  title(s, heading);
  text(s, note, { x: 0.5, y: 0.95, w: 9, h: 0.28, fontSize: 11, color: C.text2 });
  data.weeks.forEach((w, i) => {
    const x = 0.5 + i * 4.6, colW = 4.4;
    text(s, `${w.title.split(":")[0].toUpperCase()}  ·  ${w.dates}`, { x, y: 1.35, w: colW, h: 0.25, fontSize: 10, bold: true, color: C.accent1 });
    w.days.forEach((d, j) => {
      const it = d[key], y = 1.7 + j * 0.49;
      const tint = statusTint(it.status);
      card(s, x, y, colW, 0.42, tint.fill, tint.transparency);
      dot(s, x + 0.12, y + 0.14, 0.14, it.status);
      text(s, d.day, { x: x + 0.36, y, w: 0.4, h: 0.42, fontSize: 10, bold: true, color: C.text2, valign: "middle" });
      text(s, it.title, { x: x + 0.78, y, w: colW - 0.9, h: 0.42, fontSize: 11, valign: "middle" });
    });
  });
}
dailyTrackSlide("Linux & Networking drills", "drill", "15-min hard cap · practise on files from the project · lab: an ubuntu:24.04 container, then a Multipass VM");
dailyTrackSlide("Tech & AI bites", "bite", "15 min a day to stay current · week 2 picks are suggestions; swap any at the start of the week");

// System design
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Tracks" });
  title(s, "System Design track");
  const sd = data.systemDesign;
  // Method
  card(s, 0.5, 1.05, 2.7, 3.95, C.accent5, 90);
  text(s, "METHOD (BUILD-FIRST)", { x: 0.68, y: 1.18, w: 2.4, h: 0.25, fontSize: 10, bold: true, color: C.accent5 });
  text(s, sd.approach.map((a, i) => ({ text: a, options: { bullet: { indent: 12 }, breakLine: i < sd.approach.length - 1 } })),
    { x: 0.68, y: 1.5, w: 2.4, h: 3.4, fontSize: 11, paraSpaceAfter: 6 });
  // Reading
  text(s, "READING ORDER", { x: 3.45, y: 1.05, w: 3.0, h: 0.25, fontSize: 10, bold: true, color: C.text2 });
  sd.reading.forEach((r, i) => {
    const y = 1.38 + i * 0.6;
    dot(s, 3.45, y + 0.05, 0.13, r.status);
    text(s, r.title, { x: 3.67, y, w: 2.85, h: 0.22, fontSize: 11, bold: true, fit: "shrink" });
    text(s, r.why, { x: 3.67, y: y + 0.23, w: 2.85, h: 0.3, fontSize: 9, color: C.text2 });
  });
  // Exercises
  text(s, "EXERCISE LADDER", { x: 6.75, y: 1.05, w: 2.75, h: 0.25, fontSize: 10, bold: true, color: C.text2 });
  sd.exercises.forEach((e, i) => {
    const y = 1.38 + i * 0.72;
    const tint = statusTint(e.status);
    card(s, 6.75, y, 2.75, 0.62, tint.fill, tint.transparency);
    text(s, String(i + 1), { x: 6.85, y: y + 0.11, w: 0.4, h: 0.4, fontSize: 18, bold: true, color: C.accent5, valign: "middle" });
    text(s, e.title, { x: 7.25, y: y + 0.06, w: 2.15, h: 0.34, fontSize: 10, bold: true });
    text(s, `after ${e.after}`, { x: 7.25, y: y + 0.4, w: 2.15, h: 0.18, fontSize: 8, color: C.text2 });
  });
}

// ---------- Retro + log ----------
pres.addSection({ title: "Retro & Log" });
{
  const r = data.retros[data.retros.length - 1];
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Retro & Log" });
  title(s, r.title);
  const cols = [
    ["Went well", "+", r.wentWell, C.accent3],
    ["To improve", "!", r.toImprove, C.accent2],
    ["Action items", "→", r.actions, C.accent5],
  ];
  cols.forEach(([label, sym, items, color], i) => {
    const x = 0.5 + i * 3.05, w = 2.9;
    card(s, x, 1.05, w, 3.95, color, 90);
    s.addShape(S.OVAL, { x: x + 0.2, y: 1.22, w: 0.42, h: 0.42, fill: { color }, line: { type: "none" } });
    text(s, sym, { x: x + 0.2, y: 1.22, w: 0.42, h: 0.42, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle" });
    text(s, label, { x: x + 0.75, y: 1.22, w: w - 0.9, h: 0.42, fontSize: 15, bold: true, valign: "middle" });
    text(s, items.map((t, j) => ({ text: t, options: { bullet: { indent: 12 }, breakLine: j < items.length - 1 } })),
      { x: x + 0.2, y: 1.8, w: w - 0.35, h: 3.1, fontSize: 11, paraSpaceAfter: 8 });
  });
}
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Retro & Log" });
  title(s, "Daily log");
  const rows = [...data.log].reverse().slice(0, 8);
  text(s, String(data.log.length), { x: 0.5, y: 1.05, w: 1.6, h: 0.7, fontSize: 40, bold: true, color: C.accent1, valign: "middle" });
  text(s, "sessions logged", { x: 0.5, y: 1.75, w: 1.6, h: 0.25, fontSize: 10, color: C.text2 });
  s.addTable(
    [
      [
        { text: "Date", options: { bold: true, color: C.background1, fill: { color: C.accent1 } } },
        { text: "What got done", options: { bold: true, color: C.background1, fill: { color: C.accent1 } } },
      ],
      ...rows.map((l, i) => [
        { text: l.date, options: { bold: true, fill: { color: i % 2 ? C.background1 : C.background2 } } },
        { text: l.summary, options: { fill: { color: i % 2 ? C.background1 : C.background2 } } },
      ]),
    ],
    { x: 2.3, y: 1.05, w: 7.2, colW: [1.3, 5.9], fontSize: 11, color: C.text1, valign: "middle", margin: 0.08, border: { type: "none" } }
  );
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log(`Built ${path.relative(process.cwd(), OUT) || OUT}: ${required.length} tracked items, ${count(required, "done")} done`);
})().catch((e) => { console.error(e); process.exit(1); });
