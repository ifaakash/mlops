// Generates homelab.pptx from homelab.json.  Usage: npm run build
// Adapted from ../tracker/build.js (same theme, masters and helpers).
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("./lib/apply_theme.js");

const data = JSON.parse(fs.readFileSync(path.join(__dirname, "homelab.json"), "utf8"));
const OUT = path.join(__dirname, "homelab.pptx");

// ---------- Theme ----------
const THEME = {
  name: "Tailnet Homelab",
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
const allTasks = data.phases.flatMap((p) => p.tasks.map((t) => ({ ...t, phase: p.id })));
const required = allTasks.filter((t) => !t.optional);
const count = (list, s) => list.filter((t) => t.status === s).length;

function phaseStatus(p) {
  const req = p.tasks.filter((t) => !t.optional);
  if (req.length && req.every((t) => t.status === "done")) return "done";
  if (p.id === data.meta.currentPhase || req.some((t) => t.status !== "todo")) return "doing";
  return "todo";
}
const cleanTitle = (t) => t.replace(/^Side quest:\s*/, "");
// Rough line count for wrapped text: chars per line from box width and font size
const lines = (text, wIn, pt) => Math.max(1, Math.ceil(text.length / Math.floor((wIn * 72) / (pt * 0.5))));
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
function circle(slide, x, y, d, color) {
  slide.addShape(S.OVAL, { x, y, w: d, h: d, fill: { color }, line: { type: "none" } });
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
function bullets(items) {
  return items.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < items.length - 1 } }));
}
const NODE_COLOR = { control: C.accent1, edge: C.accent5, burst: C.accent2 };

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
  text(s, [
    { text: "Now:  ", options: { bold: true, color: C.accent1 } },
    { text: `${phase.id} ${phase.name}  ·  ${phase.window}`, options: { color: C.background1 } },
  ], { x: 0.6, y: 4.35, w: 8.8, h: 0.35, fontSize: 14 });
  text(s, `Updated ${data.meta.updated}  ·  ${data.meta.owner}`, { x: 0.6, y: 4.75, w: 8.8, h: 0.3, fontSize: 11, color: C.accent4 });
}

// ---------- Slide 2: North Star + tracks ----------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Overview" });
  title(s, "North Star and the six tracks");
  card(s, 0.5, 1.1, 4.2, 2.45, C.accent1, 88);
  text(s, "THE END GOAL", { x: 0.75, y: 1.3, w: 3.7, h: 0.25, fontSize: 10, bold: true, color: C.accent1 });
  text(s, data.meta.northStar, { x: 0.75, y: 1.6, w: 3.7, h: 1.85, fontSize: 13, italic: true });
  text(s, "DESIGN PRINCIPLES", { x: 0.5, y: 3.75, w: 4.2, h: 0.25, fontSize: 10, bold: true, color: C.text2 });
  data.meta.principles.forEach((r, i) => {
    const x = 0.5 + i * 1.43;
    card(s, x, 4.05, 1.34, 0.95);
    text(s, r.label, { x: x + 0.12, y: 4.13, w: 1.12, h: 0.4, fontSize: 11, bold: true, color: C.accent1 });
    text(s, r.what, { x: x + 0.12, y: 4.55, w: 1.14, h: 0.42, fontSize: 9, color: C.text2 });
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
    const st = phaseStatus(p), cx = x0 + span * i + span / 2, d = p.id === data.meta.currentPhase ? 0.66 : 0.54;
    if (p.id === data.meta.currentPhase) {
      s.addShape(S.OVAL, { x: cx - 0.43, y: lineY - 0.43, w: 0.86, h: 0.86, fill: { color: STATUS[st].color, transparency: 80 }, line: { type: "none" } });
    }
    s.addShape(S.OVAL, { x: cx - d / 2, y: lineY - d / 2, w: d, h: d, fill: { color: STATUS[st].color }, line: { type: "none" } });
    text(s, p.id, { x: cx - d / 2, y: lineY - d / 2, w: d, h: d, fontSize: 13, bold: true, color: C.background1, align: "center", valign: "middle" });
    const req = p.tasks.filter((t) => !t.optional);
    text(s, p.name, { x: cx - span / 2 + 0.04, y: 2.35, w: span - 0.08, h: 0.55, fontSize: 11, bold: true, align: "center" });
    text(s, p.window, { x: cx - span / 2 + 0.04, y: 2.9, w: span - 0.08, h: 0.3, fontSize: 9, color: C.text2, align: "center" });
    text(s, `${count(req, "done")}/${req.length}`, { x: cx - span / 2 + 0.04, y: 3.25, w: span - 0.08, h: 0.25, fontSize: 10, bold: true, color: STATUS[st].color, align: "center" });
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
  const todo = required.filter((t) => t.status === "todo" && t.phase === data.meta.currentPhase)
    .concat(required.filter((t) => t.status === "todo" && t.phase !== data.meta.currentPhase));
  const doing = allTasks.filter((t) => t.status === "doing");
  const done = allTasks.filter((t) => t.status === "done").sort((a, b) => (b.done_on || "").localeCompare(a.done_on || ""));
  const cols = [["todo", todo], ["doing", doing], ["done", done]];
  const MAX = 5;
  cols.forEach(([st, items], i) => {
    const x = 0.5 + i * 3.05, w = 2.9;
    card(s, x, 1.05, w, 0.4, STATUS[st].color, 80);
    dot(s, x + 0.15, 1.18, 0.14, st);
    text(s, STATUS[st].label, { x: x + 0.38, y: 1.05, w: 1.8, h: 0.4, fontSize: 12, bold: true, valign: "middle" });
    text(s, String(items.length), { x: x + w - 0.6, y: 1.05, w: 0.45, h: 0.4, fontSize: 12, bold: true, align: "right", valign: "middle", color: C.text2 });
    if (!items.length) {
      text(s, st === "doing" ? "Nothing started yet" : "Empty", { x, y: 1.65, w, h: 0.3, fontSize: 10, italic: true, color: C.text2, align: "center" });
    }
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

// ---------- One slide per phase ----------
pres.addSection({ title: "Phases" });
data.phases.forEach((p) => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phases" });
  const st = phaseStatus(p);
  title(s, `${p.id}  ${p.name}`);
  card(s, 7.3, 0.42, 2.2, 0.36, STATUS[st].color, 80);
  dot(s, 7.42, 0.53, 0.14, st);
  text(s, `${STATUS[st].label}  ·  ${p.window}`, { x: 7.62, y: 0.42, w: 1.85, h: 0.36, fontSize: 9, bold: true, valign: "middle", fit: "shrink" });

  // Left: goal, progress, learn chips
  const req = p.tasks.filter((t) => !t.optional);
  text(s, "GOAL", { x: 0.5, y: 1.05, w: 3.6, h: 0.22, fontSize: 10, bold: true, color: C.accent1 });
  text(s, p.goal, { x: 0.5, y: 1.3, w: 3.6, h: 1.0, fontSize: 14 });
  text(s, `${count(req, "done")}/${req.length}`, { x: 0.5, y: 2.35, w: 1.6, h: 0.6, fontSize: 36, bold: true, color: C.accent1, valign: "middle" });
  text(s, "core tasks done", { x: 0.5, y: 2.95, w: 1.8, h: 0.22, fontSize: 10, color: C.text2 });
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
  const listX = 4.5, listW = 5.0, pt = 11;
  const section = (label, tasks) => {
    if (!tasks.length) return;
    text(s, label, { x: listX, y, w: listW, h: 0.24, fontSize: 10, bold: true, color: C.text2 });
    y += 0.3;
    tasks.forEach((t) => {
      const t2 = cleanTitle(t.title), h = lines(t2, listW - 1.4, pt) * LINE(pt);
      dot(s, listX, y + 0.04, 0.13, t.status);
      text(s, t2, { x: listX + 0.22, y, w: listW - 1.35, h: h + 0.02, fontSize: pt });
      text(s, (TRACK_NAME[t.track] || "").toUpperCase(), { x: listX + listW - 1.05, y: y + 0.01, w: 1.05, h: 0.2, fontSize: 8, bold: true, color: C.text2, align: "right" });
      y += h + 0.07;
    });
    y += 0.08;
  };
  section("CORE TASKS", req);
  section("SIDE QUESTS (OPTIONAL)", p.tasks.filter((t) => t.optional));
});

// ---------- Design slides ----------
pres.addSection({ title: "Design" });

// Topology: one card per node class
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Design" });
  title(s, "Topology: three node classes on one tailnet");
  data.nodes.forEach((n, i) => {
    const x = 0.5 + i * 3.05, w = 2.9, y = 1.05, color = NODE_COLOR[n.class];
    card(s, x, y, w, 3.6, color, 90);
    circle(s, x + 0.2, y + 0.2, 0.16, color);
    text(s, n.class.toUpperCase(), { x: x + 0.45, y: y + 0.15, w: w - 0.6, h: 0.26, fontSize: 10, bold: true, color, valign: "middle" });
    text(s, n.machine, { x: x + 0.2, y: y + 0.5, w: w - 0.4, h: 0.32, fontSize: 15, bold: true });
    text(s, n.spec, { x: x + 0.2, y: y + 0.84, w: w - 0.4, h: 0.22, fontSize: 10, color: C.text2 });
    const rows = [["TAG", n.tag], ["TAINT", n.taint], ["LABEL", n.label]];
    rows.forEach(([k, v], j) => {
      const ry = y + 1.18 + j * 0.3;
      text(s, k, { x: x + 0.2, y: ry, w: 0.6, h: 0.24, fontSize: 8, bold: true, color: C.text2, valign: "middle" });
      text(s, v, { x: x + 0.8, y: ry, w: w - 1.0, h: 0.24, fontSize: 9, valign: "middle", fit: "shrink" });
    });
    text(s, "RUNS", { x: x + 0.2, y: y + 2.15, w: w - 0.4, h: 0.22, fontSize: 8, bold: true, color: C.text2 });
    text(s, bullets(n.runs), { x: x + 0.2, y: y + 2.38, w: w - 0.35, h: 1.15, fontSize: 10, paraSpaceAfter: 2 });
  });
  card(s, 0.5, 4.75, 9, 0.36);
  text(s, [
    { text: "TAILNET  ", options: { bold: true, color: C.accent1 } },
    { text: "All nodes join over Tailscale. k3s binds to tailscale0: no ports open at home. One server, so the Pi is a known SPOF.", options: { color: C.text1 } },
  ], { x: 0.65, y: 4.75, w: 8.7, h: 0.36, fontSize: 10, valign: "middle", fit: "shrink" });
}

// Scheduling model
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Design" });
  title(s, "Scheduling: taints keep pods out, selectors pull them in");
  const head = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.accent1 } } });
  const podNeeds = {
    control: "Nothing: default home for every pod",
    edge: "toleration edge=true + nodeSelector node-class=edge",
    burst: "toleration burst=true + nodeSelector node-class=burst",
  };
  s.addTable(
    [
      [head("Node class"), head("Taint on node"), head("Label on node"), head("Pod needs, to run there")],
      ...data.nodes.map((n, i) => {
        const fill = { color: i % 2 ? C.background1 : C.background2 };
        return [
          { text: n.class, options: { bold: true, color: NODE_COLOR[n.class], fill } },
          { text: n.taint.replace(/ \(.*\)$/, ""), options: { fill } },
          { text: n.label, options: { fill } },
          { text: podNeeds[n.class], options: { fill } },
        ];
      }),
    ],
    { x: 0.5, y: 1.05, w: 9, colW: [1.1, 1.85, 1.7, 4.35], fontSize: 10, color: C.text1, valign: "middle", margin: 0.06, border: { type: "none" }, rowH: 0.32 }
  );

  // Rule card
  card(s, 0.5, 2.5, 9, 0.75, C.accent5, 88);
  text(s, "THE RULE", { x: 0.7, y: 2.58, w: 2, h: 0.22, fontSize: 10, bold: true, color: C.accent5 });
  text(s, "A toleration only allows a pod onto a tainted node. A nodeSelector is what puts it there. To pin a pod to edge or burst, it needs both.",
    { x: 0.7, y: 2.82, w: 8.6, h: 0.38, fontSize: 12 });

  // Burst stop/start flow
  text(s, "BURST NODE (AWS, STOP/START): WHAT HAPPENS ON AUTO-SHUTDOWN", { x: 0.5, y: 3.45, w: 9, h: 0.22, fontSize: 10, bold: true, color: C.text2 });
  const steps = data.burstFlow, n = steps.length, gap = 0.3, w = (9 - gap * (n - 1)) / n;
  steps.forEach((st, i) => {
    const x = 0.5 + i * (w + gap), y = 3.75;
    card(s, x, y, w, 1.25);
    circle(s, x + 0.15, y + 0.15, 0.34, C.accent2);
    text(s, String(i + 1), { x: x + 0.15, y: y + 0.15, w: 0.34, h: 0.34, fontSize: 12, bold: true, color: C.background1, align: "center", valign: "middle" });
    text(s, st.step, { x: x + 0.58, y: y + 0.15, w: w - 0.7, h: 0.34, fontSize: 12, bold: true, valign: "middle" });
    text(s, st.what, { x: x + 0.15, y: y + 0.6, w: w - 0.3, h: 0.55, fontSize: 10, color: C.text2 });
    if (i < n - 1) text(s, "→", { x: x + w, y: y + 0.4, w: gap, h: 0.4, fontSize: 16, bold: true, color: C.accent4, align: "center", valign: "middle" });
  });
}

// Access model
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Design" });
  title(s, "Access: Git is the only door for the friend");
  const colors = [C.accent1, C.accent5];
  data.access.forEach((a, i) => {
    const x = 0.5 + i * 4.6, w = 4.4, y = 1.05, color = colors[i];
    card(s, x, y, w, 2.3, color, 90);
    circle(s, x + 0.2, y + 0.2, 0.42, color);
    text(s, a.who[0], { x: x + 0.2, y: y + 0.2, w: 0.42, h: 0.42, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle" });
    text(s, a.who, { x: x + 0.75, y: y + 0.17, w: 2.5, h: 0.28, fontSize: 15, bold: true });
    text(s, a.role.toUpperCase(), { x: x + 0.75, y: y + 0.45, w: 2.5, h: 0.2, fontSize: 9, bold: true, color });
    [["NETWORK", a.network], ["CLUSTER", a.cluster], ["GIT", a.git]].forEach(([k, v], j) => {
      const ry = y + 0.85 + j * 0.45;
      text(s, k, { x: x + 0.2, y: ry, w: 0.85, h: 0.36, fontSize: 9, bold: true, color: C.text2, valign: "middle" });
      text(s, v, { x: x + 1.05, y: ry, w: w - 1.25, h: 0.36, fontSize: 11, valign: "middle" });
    });
  });
  text(s, "HOW A FRIEND'S CHANGE REACHES THE CLUSTER", { x: 0.5, y: 3.6, w: 9, h: 0.22, fontSize: 10, bold: true, color: C.text2 });
  const flow = [
    ["Open PR", "edits apps/friend/"],
    ["Review", "CODEOWNERS + checks"],
    ["Merge main", "branch protection"],
    ["Argo CD sync", "AppProject 'friend'"],
    ["Runs", "friend-* namespace, quota"],
  ];
  const gap = 0.25, w = (9 - gap * (flow.length - 1)) / flow.length;
  flow.forEach(([h, sub], i) => {
    const x = 0.5 + i * (w + gap), y = 3.9;
    card(s, x, y, w, 0.95, i === flow.length - 1 ? C.accent3 : C.background2, i === flow.length - 1 ? 85 : 0);
    text(s, h, { x: x + 0.12, y: y + 0.13, w: w - 0.24, h: 0.3, fontSize: 12, bold: true });
    text(s, sub, { x: x + 0.12, y: y + 0.47, w: w - 0.24, h: 0.4, fontSize: 9, color: C.text2 });
    if (i < flow.length - 1) text(s, "→", { x: x + w, y: y + 0.27, w: gap, h: 0.4, fontSize: 14, bold: true, color: C.accent4, align: "center", valign: "middle" });
  });
}

// ---------- Retro + log ----------
pres.addSection({ title: "Retro & Log" });
if (data.retros.length) {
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
    circle(s, x + 0.2, 1.22, 0.42, color);
    text(s, sym, { x: x + 0.2, y: 1.22, w: 0.42, h: 0.42, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle" });
    text(s, label, { x: x + 0.75, y: 1.22, w: w - 0.9, h: 0.42, fontSize: 15, bold: true, valign: "middle" });
    text(s, bullets(items), { x: x + 0.2, y: 1.8, w: w - 0.35, h: 3.1, fontSize: 11, paraSpaceAfter: 8 });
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
  console.log(`Built ${path.relative(process.cwd(), OUT) || OUT}: ${required.length} tracked tasks, ${count(required, "done")} done`);
})().catch((e) => { console.error(e); process.exit(1); });
