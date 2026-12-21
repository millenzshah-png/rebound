// Rebound pitch deck, Oct 2026. All graphics are drawn from shapes or native charts.
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const HEX = {
  asphalt: "14171A", asphalt2: "1C2126", ink: "F0EFE9", ink2: "A2ABB1",
  light: "F3F4F0", light2: "E3E6DF", dark: "15181A", mid: "4C555A",
  court: "2F8F6F", courtDk: "1F6B52", ball: "E0812F", ballDk: "A9571A", rule: "CDD2CB",
};
const THEME = {
  name: "Rebound", headFontFace: "Arial", bodyFontFace: "Arial",
  colors: {
    dk1: HEX.dark, lt1: "FFFFFF", dk2: HEX.asphalt, lt2: HEX.light,
    accent1: HEX.court, accent2: HEX.ball, accent3: HEX.courtDk, accent4: HEX.ballDk,
    accent5: HEX.mid, accent6: HEX.ink2, hlink: HEX.courtDk, folHlink: HEX.mid,
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625
pres.theme = { headFontFace: "Arial", bodyFontFace: "Arial" };
pres.title = "Rebound";
pres.author = "Millen Shah";

const W = 10, H = 5.625, M = 0.55;

pres.defineSlideMaster({
  title: "DARK",
  background: { color: HEX.asphalt },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: M, y: 0.4, w: W - 2 * M, h: 0.8,
      fontSize: 30, bold: true, color: HEX.ink, valign: "top", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: W - 0.9, y: H - 0.42, w: 0.4, h: 0.25, fontSize: 9, color: HEX.ink2, align: "right" },
});
pres.defineSlideMaster({
  title: "LIGHT",
  background: { color: HEX.light },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: M, y: 0.4, w: W - 2 * M, h: 0.8,
      fontSize: 30, bold: true, color: HEX.dark, valign: "top", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: W - 0.9, y: H - 0.42, w: 0.4, h: 0.25, fontSize: 9, color: HEX.mid, align: "right" },
});

// small uppercase label above a title
function kicker(s, text, dark) {
  s.addText(text.toUpperCase(), { x: M, y: 0.18, w: 6, h: 0.22, fontSize: 10, bold: true,
    charSpacing: 3, color: dark ? HEX.court : HEX.courtDk, margin: 0, isTextBox: true });
}
function T(s, text) { s.addText(text, { placeholder: "title" }); }
function txt(s, text, o) { s.addText(text, Object.assign({ margin: 0, isTextBox: true, fontSize: 14, valign: "top" }, o)); }

// half-court plan, baseline at top. x,y = top-left, w = width in inches (court is 50' x 42')
function court(s, x, y, w, o = {}) {
  const k = w / 50, line = o.line || HEX.ink, lw = o.lw || 1.25;
  const L = { color: line, width: lw };
  const X = (ft) => x + ft * k, Y = (ft) => y + ft * k;
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 42 * k, fill: { color: o.fill || HEX.court, transparency: o.fillT ?? 80 }, line: L });
  s.addShape(pres.shapes.RECTANGLE, { x: X(19), y: Y(0), w: 12 * k, h: 19 * k, fill: { type: "none" }, line: L });
  s.addShape(pres.shapes.OVAL, { x: X(19), y: Y(13), w: 12 * k, h: 12 * k, fill: { type: "none" }, line: L });
  // three-point arc: radius 19.75 around the rim (25, 5.25); meets the baseline at ~-15.4 deg
  const r = 19.75, cy = 5.25;
  s.addShape(pres.shapes.ARC, { x: X(25 - r), y: Y(cy - r), w: 2 * r * k, h: 2 * r * k,
    angleRange: [344.6, 195.4], fill: { type: "none" }, line: L });
  // half of the centre circle on the far line
  s.addShape(pres.shapes.ARC, { x: X(19), y: Y(36), w: 12 * k, h: 12 * k, angleRange: [180, 0], fill: { type: "none" }, line: L });
  // backboard + rim
  s.addShape(pres.shapes.LINE, { x: X(22), y: Y(4), w: 6 * k, h: 0, line: { color: line, width: lw * 1.6 } });
  s.addShape(pres.shapes.OVAL, { x: X(25) - 0.75 * k, y: Y(5.25) - 0.75 * k, w: 1.5 * k, h: 1.5 * k,
    fill: { type: "none" }, line: { color: HEX.ball, width: lw * 1.4 } });
  return 42 * k;
}

// ── 1. Title ──────────────────────────────────────────────
{
  const s = pres.addSlide({ masterName: "DARK" });
  s.addText("REBOUND", { x: M, y: 0.75, w: 5, h: 0.3, fontSize: 13, bold: true, charSpacing: 8, color: HEX.court, margin: 0, isTextBox: true });
  s.addText("Turn the empty lot into a court", { placeholder: "title", y: 1.15, w: 4.9, h: 1.7, fontSize: 40, valign: "top" });
  txt(s, "Basketball half courts built from recycled-plastic tiles, on vacant land where the nearest hoop is miles away.",
    { x: M, y: 2.95, w: 4.6, h: 0.9, fontSize: 16, color: HEX.ink2 });
  txt(s, [
    { text: "Fiscally sponsored by HCB (Hack Club)", options: { bold: true, color: HEX.ink, breakLine: true } },
    { text: "Millen Shah  ·  [removed]  ·  October 2026", options: { color: HEX.ink2 } },
  ], { x: M, y: 4.3, w: 4.8, h: 0.6, fontSize: 12 });
  court(s, 5.85, 0.85, 3.6, {});
  txt(s, "50′ × 42′  ·  2,100 SQ FT", { x: 5.85, y: 0.85 + 42 * 3.6 / 50 + 0.15, w: 3.6, h: 0.3, fontSize: 11, bold: true, color: HEX.ink2, align: "center", charSpacing: 2 });
}

// ── 2. Problem ────────────────────────────────────────────
{
  const s = pres.addSlide({ masterName: "LIGHT" });
  kicker(s, "The problem");
  T(s, "Three problems, one empty lot");
  const items = [
    ["2+ mi", "Nowhere to play", "Distance from our first site to the nearest public court, in either direction. On foot, that is not a court."],
    ["9%", "Plastic that's never reused", "Share of all plastic ever made that has been recycled. The rest is landfilled, burned or littered."],
    ["~60k lb", "The concrete problem", "Estimated CO₂ in the materials for a conventional poured-concrete court, before a single shot goes up."],
  ];
  const cw = (W - 2 * M - 0.6) / 3;
  items.forEach(([n, h, p], i) => {
    const x = M + i * (cw + 0.3), y = 1.45;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: cw, h: 3.3, fill: { color: "FFFFFF" }, line: { color: HEX.rule, width: 0.75 } });
    txt(s, n, { x: x + 0.25, y: y + 0.3, w: cw - 0.5, h: 0.8, fontSize: 40, bold: true, color: i === 2 ? HEX.ballDk : HEX.courtDk });
    txt(s, h, { x: x + 0.25, y: y + 1.25, w: cw - 0.5, h: 0.35, fontSize: 16, bold: true, color: HEX.dark });
    txt(s, p, { x: x + 0.25, y: y + 1.7, w: cw - 0.5, h: 1.45, fontSize: 13, color: HEX.mid });
  });
  txt(s, "CO₂ figure is a published-data estimate, not a measured result.", { x: M, y: 4.95, w: 7, h: 0.25, fontSize: 10, color: HEX.mid });
  s.addNotes("2 mi: nearest courts to the Huntington site are Ritter Park (2.0-2.2 mi) and McClelland Park (2.4 mi), checked on satellite imagery. 9%: Geyer, Jambeck & Law (2017). 60,000 lbs CO2: estimated range comparing poured concrete to modular tile.");
}

// ── 3. The idea: concrete vs tile ─────────────────────────
{
  const s = pres.addSlide({ masterName: "DARK" });
  kicker(s, "The idea", true);
  T(s, "A court that snaps together, not one that's poured");
  const colW = (W - 2 * M - 0.4) / 2;
  const cols = [
    ["Poured concrete court", HEX.ink2, ["Heavy carbon footprint before anyone plays", "Cracks need full resurfacing", "Water pools on the surface", "Weeks of curing and heavy equipment"]],
    ["Rebound tile court", HEX.court, ["Tiles made from recycled plastic", "Swap one worn tile, not the whole court", "Permeable: drains through open joints", "Tiles snap down in 2–3 days, no adhesive"]],
  ];
  cols.forEach(([h, c, list], i) => {
    const x = M + i * (colW + 0.4), y = 1.5;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: colW, h: 3.3, fill: { color: i ? "203A31" : HEX.asphalt2 }, line: { color: i ? HEX.court : "39424A", width: 1 } });
    txt(s, h, { x: x + 0.3, y: y + 0.25, w: colW - 0.6, h: 0.4, fontSize: 18, bold: true, color: i ? HEX.ink : HEX.ink2 });
    list.forEach((li, j) => {
      const yy = y + 0.95 + j * 0.56;
      s.addShape(i ? pres.shapes.OVAL : pres.shapes.RECTANGLE, { x: x + 0.32, y: yy + 0.07, w: 0.13, h: 0.13, fill: { color: i ? HEX.ball : "6E787E" }, line: { type: "none" } });
      txt(s, li, { x: x + 0.6, y: yy, w: colW - 0.9, h: 0.5, fontSize: 14, color: i ? HEX.ink : HEX.ink2 });
    });
  });
}

// ── 4. How it gets built ─────────────────────────────────
{
  const s = pres.addSlide({ masterName: "LIGHT" });
  kicker(s, "Method");
  T(s, "Five steps from vacant lot to opening day");
  const steps = [
    ["Secure the site", "Lease, license or transfer from the city land bank, plus written zoning sign-off", "City"],
    ["Clear & grade", "Remove debris, level and compact the subgrade", "Contractor"],
    ["Lay the base", "Geotextile, then 4–6″ of plate-compacted crushed stone", "Contractor"],
    ["Snap the tiles", "~2,100 interlocking recycled tiles, no adhesive, 2–3 days", "Community"],
    ["Hoop, lines, plaque", "In-ground adjustable hoop, court striping, dedication plaque", "Community"],
  ];
  const n = steps.length, gap = 0.18, bw = (W - 2 * M - gap * (n - 1)) / n, y = 1.55;
  steps.forEach(([h, p, who], i) => {
    const x = M + i * (bw + gap);
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: bw, h: 2.95, fill: { color: "FFFFFF" }, line: { color: HEX.rule, width: 0.75 } });
    s.addShape(pres.shapes.OVAL, { x: x + 0.2, y: y + 0.22, w: 0.5, h: 0.5, fill: { color: HEX.court }, line: { type: "none" } });
    s.addText(String(i + 1), { x: x + 0.2, y: y + 0.22, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0, isTextBox: true });
    txt(s, h, { x: x + 0.2, y: y + 0.88, w: bw - 0.35, h: 0.55, fontSize: 14, bold: true, color: HEX.dark });
    txt(s, p, { x: x + 0.2, y: y + 1.45, w: bw - 0.35, h: 1.1, fontSize: 11, color: HEX.mid });
    txt(s, who.toUpperCase(), { x: x + 0.2, y: y + 2.55, w: bw - 0.35, h: 0.25, fontSize: 9, bold: true, charSpacing: 2, color: who === "Community" ? HEX.ballDk : HEX.courtDk });
  });
  txt(s, "About 6 months from site agreement to opening. The base is hired out to a licensed local contractor; the tiles go down with the neighborhood.",
    { x: M, y: 4.7, w: W - 2 * M - 0.6, h: 0.5, fontSize: 13, color: HEX.dark });
}

// ── 5. What one court is ─────────────────────────────────
{
  const s = pres.addSlide({ masterName: "DARK" });
  kicker(s, "The build", true);
  T(s, "What one court is, exactly");
  const cx = M + 0.35, cy = 1.55, cwid = 4.2;
  const ch = court(s, cx, cy, cwid, {});
  // dimension lines
  s.addShape(pres.shapes.LINE, { x: cx, y: cy + ch + 0.2, w: cwid, h: 0, line: { color: HEX.ink2, width: 0.75, beginArrowType: "arrow", endArrowType: "arrow" } });
  txt(s, "50′", { x: cx, y: cy + ch + 0.27, w: cwid, h: 0.25, fontSize: 11, color: HEX.ink2, align: "center" });
  s.addShape(pres.shapes.LINE, { x: cx - 0.2, y: cy, w: 0, h: ch, line: { color: HEX.ink2, width: 0.75, beginArrowType: "arrow", endArrowType: "arrow" } });
  txt(s, "42′", { x: cx - 0.6, y: cy + ch / 2 - 0.12, w: 0.35, h: 0.25, fontSize: 11, color: HEX.ink2, align: "right" });
  const stats = [["2,100 sq ft", "High-school half court"], ["≈2,100", "Recycled PP tiles, ~1 sq ft each"], ["19′9″", "Three-point arc, 12′ key"], ["~$30,000", "All-in build cost"]];
  stats.forEach(([n, l], i) => {
    const x = 5.6 + (i % 2) * 1.95, y = 1.6 + Math.floor(i / 2) * 1.3;
    txt(s, n, { x, y, w: 1.9, h: 0.5, fontSize: 22, bold: true, color: i === 3 ? HEX.ball : HEX.ink });
    txt(s, l, { x, y: y + 0.52, w: 1.75, h: 0.55, fontSize: 11, color: HEX.ink2 });
  });
  txt(s, "No lights or utilities: a daylight court. A full court (94′) doesn't fit the first site.", { x: 5.6, y: 4.3, w: 3.85, h: 0.6, fontSize: 12, color: HEX.ink2 });
}

// ── 6. Ground cross-section ──────────────────────────────
{
  const s = pres.addSlide({ masterName: "LIGHT" });
  kicker(s, "Under the surface");
  T(s, "No slab: tile over a compacted stone base");
  const x = M, w = 5.0;
  const layers = [
    ["Interlocking recycled tile", 0.32, HEX.court, "FFFFFF"],
    ["Crushed stone, 4–6″, plate-compacted", 0.95, "9AA19A", HEX.dark],
    ["Geotextile fabric", 0.14, HEX.ballDk, "FFFFFF"],
    ["Compacted subgrade", 1.05, "8C7A63", "FFFFFF"],
  ];
  let y = 1.6;
  layers.forEach(([lab, h, fill, tc], i) => {
    s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: HEX.light, width: 0.5 } });
    if (h > 0.2) txt(s, lab, { x: x + 0.2, y, w: w - 0.4, h, fontSize: 13, bold: i === 0, color: tc, valign: "middle" });
    else txt(s, lab, { x: x + w + 0.15, y: y - 0.06, w: 1.6, h: 0.26, fontSize: 11, color: HEX.ballDk, bold: true });
    y += h;
  });
  // drainage arrows through tile joints
  [1.0, 2.2, 3.4, 4.6].forEach((dx) => s.addShape(pres.shapes.LINE, { x: x + dx, y: 1.3, w: 0, h: 0.75, line: { color: "3D7EA6", width: 1.5, endArrowType: "triangle" } }));
  txt(s, "Rain drains through open joints", { x: x + 1.2, y: 1.18, w: 3, h: 0.25, fontSize: 10, color: "3D7EA6", bold: true });
  const pts = [["Drains, doesn't pool", "Permeable surface sends water into the stone base."], ["Fixed one tile at a time", "A worn or damaged tile unclips and swaps out in minutes."], ["The hard part is hired out", "A licensed local contractor does grading and base, the work that has to be right."]];
  pts.forEach(([h, p], i) => {
    const yy = 1.55 + i * 1.08;
    txt(s, h, { x: 6.35, y: yy, w: 3.1, h: 0.3, fontSize: 15, bold: true, color: HEX.dark });
    txt(s, p, { x: 6.35, y: yy + 0.33, w: 3.1, h: 0.65, fontSize: 12, color: HEX.mid });
  });
}

// ── 7. First site ────────────────────────────────────────
{
  const s = pres.addSlide({ masterName: "DARK" });
  kicker(s, "First site", true);
  T(s, "Huntington, West Virginia");
  // three adjacent lots, ~75 ft frontage x ~69 ft deep, court overlaid
  const k = 0.052, lx = M + 0.1, ly = 1.6;
  const lots = [[0.04, "Lot A · 0.04 ac"], [0.03, "Lot B · 0.03 ac"], [0.05, "Lot C · 0.05 ac"]];
  const depth = 69, totalFront = 75;
  let ox = lx;
  lots.forEach(([ac, lab]) => {
    const fw = totalFront * ac / 0.12;
    s.addShape(pres.shapes.RECTANGLE, { x: ox, y: ly, w: fw * k, h: depth * k, fill: { color: HEX.asphalt2 }, line: { color: HEX.ink2, width: 0.75, dashType: "dash" } });
    txt(s, lab, { x: ox + 0.05, y: ly + depth * k + 0.08, w: fw * k, h: 0.22, fontSize: 9, color: HEX.ink2, align: "center" });
    ox += fw * k;
  });
  court(s, lx + (totalFront - 50) / 2 * k, ly + 0.35, 50 * k, { lw: 1 });
  txt(s, "STREET FRONTAGE ≈ 75′", { x: lx, y: ly - 0.32, w: totalFront * k, h: 0.22, fontSize: 9, bold: true, charSpacing: 2, color: HEX.ink2, align: "center" });

  const rx = 5.0, facts = [
    ["Land", "3 adjacent vacant land-bank lots, ~0.12 acres, available as one bundled application"],
    ["Zoning", "R-4. City senior planner confirmed in writing: a public park & recreation facility is a permitted use"],
    ["Need", "Nearest public courts: Ritter Park (2.0–2.2 mi) and McClelland Park (2.4 mi)"],
    ["Status", "Application not yet filed. It goes to the Land Reuse Agency board once build funding is in place"],
  ];
  facts.forEach(([k2, v], i) => {
    const y = 1.45 + i * 0.85;
    txt(s, k2.toUpperCase(), { x: rx, y, w: 0.95, h: 0.3, fontSize: 10, bold: true, charSpacing: 2, color: i === 3 ? HEX.ball : HEX.court });
    txt(s, v, { x: rx + 1.0, y: y - 0.03, w: 3.45, h: 0.8, fontSize: 13, color: HEX.ink });
  });
}

// ── 8. Budget ────────────────────────────────────────────
{
  const s = pres.addSlide({ masterName: "LIGHT" });
  kicker(s, "Budget");
  T(s, "Where $30,000 goes");
  const labels = ["Site prep & stone base", "Recycled tile surface", "Contingency (~12%)", "Hoop system", "Logistics & permits", "Striping & hardware"];
  const vals = [13000, 8500, 3500, 2500, 1500, 1000];
  s.addChart(pres.charts.BAR, [{ name: "Cost", labels, values: vals }], {
    x: M - 0.1, y: 1.3, w: 5.9, h: 3.7, barDir: "bar", catAxisOrientation: "maxMin",
    chartColors: [HEX.court], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "$#,##0",
    dataLabelColor: HEX.dark, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: HEX.dark, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt",
    valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    catAxisLineShow: false, showLegend: false, barGapWidthPct: 45, valAxisMaxVal: 16000,
  });
  const x = 6.6;
  txt(s, "$30,000", { x, y: 1.45, w: 2.9, h: 0.65, fontSize: 36, bold: true, color: HEX.courtDk });
  txt(s, "per court, all-in", { x, y: 2.08, w: 2.9, h: 0.3, fontSize: 13, color: HEX.mid });
  txt(s, [
    { text: "Plus an upkeep reserve raised up front: target under $1,500 a year.", options: { breakLine: true } },
    { text: " ", options: { breakLine: true, fontSize: 6 } },
    { text: "Planning estimates; final numbers come from a local contractor quote.", options: { color: HEX.mid, fontSize: 11 } },
  ], { x, y: 2.65, w: 2.85, h: 1.9, fontSize: 13, color: HEX.dark });
}

// ── 9. Traction timeline ─────────────────────────────────
{
  const s = pres.addSlide({ masterName: "DARK" });
  kicker(s, "Progress", true);
  T(s, "From one idea to a site and a sponsor");
  const ev = [
    ["May", "Concept & first proposal"],
    ["Aug 4", "Pitched 51 land banks & parks depts in ~20 states"],
    ["Aug 10", "Presented to the Wilkinsburg (PA) Land Bank board"],
    ["Aug", "Huntington confirms 3 adjacent lots available"],
    ["Sep 2", "Zoning cleared in writing by Huntington planning"],
    ["Sep 29", "Approved for fiscal sponsorship by HCB"],
  ];
  const y0 = 2.35, x0 = M + 0.15, x1 = W - M - 0.15, step = (x1 - x0) / (ev.length - 1);
  s.addShape(pres.shapes.LINE, { x: x0, y: y0, w: x1 - x0, h: 0, line: { color: "39424A", width: 2 } });
  ev.forEach(([d, t], i) => {
    const x = x0 + i * step, last = i === ev.length - 1;
    s.addShape(pres.shapes.OVAL, { x: x - 0.11, y: y0 - 0.11, w: 0.22, h: 0.22, fill: { color: last ? HEX.ball : HEX.court }, line: { color: HEX.asphalt, width: 2 } });
    txt(s, d, { x: x - 0.7, y: y0 - 0.52, w: 1.4, h: 0.28, fontSize: 12, bold: true, color: last ? HEX.ball : HEX.court, align: "center" });
    txt(s, t, { x: x - 0.72, y: y0 + 0.25, w: 1.44, h: 1.0, fontSize: 11, color: HEX.ink, align: "center" });
  });
  const st = [["51", "organizations pitched directly"], ["~12", "active conversations"], ["8", "states with live leads"]];
  st.forEach(([n, l], i) => {
    const x = M + i * 3.0;
    txt(s, n, { x, y: 3.85, w: 1.0, h: 0.6, fontSize: 30, bold: true, color: HEX.ink });
    txt(s, l, { x: x + 1.0, y: 3.98, w: 1.8, h: 0.5, fontSize: 12, color: HEX.ink2 });
  });
  txt(s, "Live leads: WV (Huntington, Williamson) · PA · MI · NY · OH · AR · TN · CA", { x: M, y: 4.75, w: W - 2 * M - 0.6, h: 0.3, fontSize: 11, color: HEX.ink2 });
}

// ── 10. What changed ─────────────────────────────────────
{
  const s = pres.addSlide({ masterName: "LIGHT" });
  kicker(s, "What we learned");
  T(s, "The plan got sharper as it met reality");
  const rows = [
    ["One NYC Parks pilot in Queens", "Land banks nationwide: cities already trying to put vacant parcels back into use"],
    ["Collect & recycle plastic locally", "Buy certified recycled-plastic tiles, so quality and timeline are predictable"],
    ["Revenue model & impact investors", "Grant- and donation-funded through a fiscal sponsor (HCB)"],
    ["Deed the land to Rebound", "Lease or license from the city, or a public/nonprofit holder, as zoning requires"],
  ];
  const y0 = 1.45, rh = 0.8, lw = 3.4, aw = 0.6;
  txt(s, "WAS", { x: M, y: y0 - 0.05, w: lw, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: HEX.mid });
  txt(s, "NOW", { x: M + lw + aw, y: y0 - 0.05, w: 4, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: HEX.courtDk });
  rows.forEach(([a, b], i) => {
    const y = y0 + 0.3 + i * rh;
    s.addShape(pres.shapes.RECTANGLE, { x: M, y, w: lw, h: rh - 0.15, fill: { color: HEX.light2 }, line: { type: "none" } });
    txt(s, a, { x: M + 0.18, y, w: lw - 0.3, h: rh - 0.15, fontSize: 13, color: HEX.mid, valign: "middle" });
    s.addShape(pres.shapes.RIGHT_ARROW, { x: M + lw + 0.15, y: y + (rh - 0.15) / 2 - 0.12, w: 0.3, h: 0.24, fill: { color: HEX.ball }, line: { type: "none" } });
    const bx = M + lw + aw, bw = W - M - bx;
    s.addShape(pres.shapes.RECTANGLE, { x: bx, y, w: bw, h: rh - 0.15, fill: { color: "FFFFFF" }, line: { color: HEX.court, width: 1 } });
    txt(s, b, { x: bx + 0.18, y, w: bw - 0.3, h: rh - 0.15, fontSize: 13, color: HEX.dark, valign: "middle" });
  });
}

// ── 11. The ask ──────────────────────────────────────────
{
  const s = pres.addSlide({ masterName: "DARK" });
  kicker(s, "The ask", true);
  T(s, "Three ways to put the first court on the ground");
  const asks = [
    ["FUNDING", "$30,000", "Builds one complete court. Donations go through HCB, Hack Club's fiscal sponsorship program, a 501(c)(3)."],
    ["LAND", "One unused lot", "Land banks, parks departments and cities with a vacant parcel that can take a 50′ × 42′ half court."],
    ["PARTNERS", "People who've built", "Contractors, tile suppliers and community groups willing to tell a high schooler what to get right."],
  ];
  const cw = (W - 2 * M - 0.6) / 3;
  asks.forEach(([k2, h, p], i) => {
    const x = M + i * (cw + 0.3), y = 1.5;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: cw, h: 3.0, fill: { color: i === 0 ? "203A31" : HEX.asphalt2 }, line: { color: i === 0 ? HEX.court : "39424A", width: 1 } });
    txt(s, k2, { x: x + 0.25, y: y + 0.28, w: cw - 0.5, h: 0.25, fontSize: 10, bold: true, charSpacing: 3, color: HEX.court });
    txt(s, h, { x: x + 0.25, y: y + 0.6, w: cw - 0.5, h: 0.5, fontSize: i === 0 ? 28 : 20, bold: true, color: i === 0 ? HEX.ball : HEX.ink, valign: "middle" });
    txt(s, p, { x: x + 0.25, y: y + 1.3, w: cw - 0.5, h: 1.55, fontSize: 13, color: HEX.ink2 });
  });
  txt(s, "Funders we're approaching: KABOOM!, DICK'S Sporting Goods Foundation, Project Backboard, NBPA Foundation.", { x: M, y: 4.75, w: W - 2 * M - 0.6, h: 0.3, fontSize: 11, color: HEX.ink2 });
}

// ── 12. Next steps ───────────────────────────────────────
{
  const s = pres.addSlide({ masterName: "LIGHT" });
  kicker(s, "Next steps");
  T(s, "Court #1 in Huntington, then the next lot");
  const steps = [
    ["Now", "Raise the $30,000 build fund through HCB"],
    ["Then", "File the bundled Huntington application with the Land Reuse Agency"],
    ["Next", "Lock a contractor quote and a recycled-tile supplier"],
    ["~6 mo", "Grade, base, snap the tiles, hang the hoop, open the court"],
    ["After", "Court #2 from the live pipeline of land banks"],
  ];
  steps.forEach(([w, t], i) => {
    const y = 1.45 + i * 0.68;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: M, y, w: 1.05, h: 0.48, rectRadius: 0.24, fill: { color: i === 0 ? HEX.ball : HEX.court }, line: { type: "none" } });
    s.addText(w, { x: M, y, w: 1.05, h: 0.48, fontSize: 12, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0, isTextBox: true });
    txt(s, t, { x: M + 1.3, y, w: 4.5, h: 0.48, fontSize: 14, color: HEX.dark, valign: "middle" });
  });
  court(s, 6.55, 1.55, 2.9, { line: HEX.courtDk, fill: HEX.court, fillT: 85, lw: 1 });
  txt(s, "One court a neighborhood can maintain one tile at a time is a court that's still there in ten years.", { x: 6.55, y: 4.0, w: 2.9, h: 0.9, fontSize: 12, italic: true, color: HEX.mid });
}

// ── 13. Contact ──────────────────────────────────────────
{
  const s = pres.addSlide({ masterName: "DARK" });
  s.addText("REBOUND", { x: M, y: 1.05, w: 5, h: 0.3, fontSize: 13, bold: true, charSpacing: 8, color: HEX.court, margin: 0, isTextBox: true });
  s.addText("Let's build the first one", { placeholder: "title", y: 1.45, w: 5.2, h: 1.2, fontSize: 38 });
  txt(s, "Millen Shah, founder · [removed]", { x: M, y: 2.85, w: 5.2, h: 0.3, fontSize: 14, color: HEX.ink2 });
  txt(s, "[removed]", { x: M, y: 3.35, w: 5.2, h: 0.4, fontSize: 20, bold: true, color: HEX.ball });
  txt(s, "Rebound is at the proposal stage: no court has been built yet. Fiscally sponsored by HCB (Hack Club).", { x: M, y: 4.35, w: 5.0, h: 0.55, fontSize: 11, color: HEX.ink2 });
  court(s, 6.2, 1.3, 3.2, { lw: 1 });
}

(async () => {
  const out = process.argv[2] || "Rebound_Pitch_Deck_Oct2026.pptx";
  await pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
  console.log("wrote", out);
})();
