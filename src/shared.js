/* Raduu – PowerPoint ribbon for the Public policy research decks.
   Geometry, colours and names follow ptc.py / ppr_template.pptx (guides in points = EMU / 12700).
   Plain script, no build step, served from GitHub Pages. */

const RADUU_DEFAULTS = {
  slideW: 960, slideH: 540,
  L: 48, RR: 909, MID: 480,          // left / right margin guides, centre
  CH_R: 624, TX_L: 636,              // chart | commentary split (side layout)
  T: 141, B: 486,                    // content top / bottom
  GAP: 24,
  footY: 503, footH: 16,
  fonts: "Aptos, Aptos Display",     // template theme fonts (left unset on new text so the theme applies)
  accent: "#ED324F", black: "#000000", dark: "#595959", mid: "#808080",
  gray: "#BFBFBF", light: "#D9D9D9", pale: "#F2F2F2",
  formatting: "UseDestinationTheme", // how library slides are inserted
  model: "claude-sonnet-5-5"
};

const RADUU_NAMES = {
  chartPrefix: "Spatiu think-cell Viz",
  commentary: "Comentariu",
  direction: "Directie de scriere (de sters)",
  source: "Sursa"
};

/* Text left in the library slides; the check flags it as unfinished. */
const RADUU_PLACEHOLDER_RE = /…|cifra lui|cifrele lor|Indicator \d|Eticheta \d|Capitolul \d|Pasul \d|Perioada \d|Componenta [AB\d]|Cadranul \d|Decizia sau evenimentul|\b000\b|00,0|\+0,0|Ce cifră duce ideea|explicația ta|fraza cheie/;

function raduuConfig() {
  let saved = {};
  try { saved = JSON.parse(localStorage.getItem("raduu.config") || "{}"); } catch (e) { saved = {}; }
  return Object.assign({}, RADUU_DEFAULTS, saved);
}

function raduuSaveConfig(cfg) {
  const clean = Object.assign({}, cfg);
  delete clean.apiKey;                       // the key only ever lives in the encrypted vault
  try { localStorage.setItem("raduu.config", JSON.stringify(clean)); return true; } catch (e) { return false; }
}

function raduuSupports(version) {
  try { return Office.context.requirements.isSetSupported("PowerPointApi", version); } catch (e) { return false; }
}

function raduuBaseUrl() {
  return location.href.replace(/[^/]*([?#].*)?$/, "");
}

/* ---------- low-level helpers ---------- */

function rStyle(s, o, c) {
  const tf = s.textFrame;
  tf.wordWrap = true;
  tf.autoSizeSetting = "AutoSizeNone";
  const m = o.inset !== undefined ? o.inset : 0;
  tf.leftMargin = m; tf.rightMargin = m; tf.topMargin = m; tf.bottomMargin = m;
  tf.verticalAlignment = o.valign || "Top";
  const f = tf.textRange.font;
  f.size = o.size || 14;
  f.color = o.color || c.black;
  f.bold = !!o.bold;
  f.italic = !!o.italic;
  tf.textRange.paragraphFormat.horizontalAlignment = o.align || "Left";
}

function rText(slide, str, rect, o, c) {
  const s = slide.shapes.addTextBox(str, rect);
  rStyle(s, o, c);
  if (o.name) s.name = o.name;
  return s;
}

/* Colour / bold / underline spans after the text is set. spans: [{start, length, color?, bold?, underline?, size?}] */
function rSpans(shape, spans) {
  if (!spans || !spans.length || !raduuSupports("1.4")) return;
  spans.forEach((sp) => {
    if (sp.length <= 0) return;
    const f = shape.textFrame.textRange.getSubstring(sp.start, sp.length).font;
    if (sp.color) f.color = sp.color;
    if (sp.bold !== undefined) f.bold = sp.bold;
    if (sp.italic !== undefined) f.italic = sp.italic;
    if (sp.size) f.size = sp.size;
    if (sp.underline) f.underline = "Single";
  });
}

/* Build text from parts [{t, color?, bold?, size?, underline?}] joined as paragraphs; returns {text, spans}. */
function rParts(parts) {
  let text = "", spans = [];
  parts.forEach((p, i) => {
    if (i) text += "\n";
    spans.push(Object.assign({ start: text.length, length: p.t.length }, p));
    text += p.t;
  });
  return { text: text, spans: spans };
}

async function raduuSelectedSlide(ctx) {
  const slides = ctx.presentation.getSelectedSlides();
  slides.load("items/id");
  await ctx.sync();
  if (!slides.items.length) throw new Error("Selectează mai întâi un slide.");
  return slides.items[0];
}

/* ---------- think-cell spaces on the current slide ---------- */

async function raduuNextViz(ctx) {
  const slides = ctx.presentation.slides;
  slides.load("items");
  await ctx.sync();
  slides.items.forEach((s) => s.shapes.load("items/name"));
  await ctx.sync();
  let max = 0;
  slides.items.forEach((s) => s.shapes.items.forEach((sh) => {
    const m = (sh.name || "").match(/^Spatiu think-cell Viz (\d+)/);
    if (m) max = Math.max(max, +m[1]);
  }));
  return max + 1;
}

function raduuSpace(slide, viz, rect, c) {
  const s = slide.shapes.addGeometricShape("Rectangle", rect);
  s.fill.clear();
  s.lineFormat.visible = true;
  s.lineFormat.color = c.gray;
  s.lineFormat.weight = 0.75;
  s.lineFormat.dashStyle = "Dash";
  const p = rParts([
    { t: "think-cell: Viz. " + viz, size: 14, bold: true, color: c.gray },
    { t: "tipul graficului din foaia Viz", size: 12, bold: false, color: c.gray },
    { t: "foaia Viz din workbook", size: 10, bold: false, color: c.gray }
  ]);
  s.textFrame.textRange.text = p.text;
  rStyle(s, { valign: "Middle", align: "Center", inset: 7.2, size: 12, color: c.gray }, c);
  s.name = RADUU_NAMES.chartPrefix + " " + viz + " (de sters)";
  return { shape: s, spans: p.spans };
}

function raduuCommentary(slide, c, rect) {
  const p = rParts([
    { t: "Indicator, anul", size: 14, bold: true, color: c.accent },
    { t: "00,0%", size: 28, bold: true, color: c.black },
    { t: "ce este cifra (valoarea absolută)", size: 14, color: c.dark },
    { t: "Ce cifră duce ideea? Anul de cotitură, vârful față de acum.", size: 14, color: c.black },
    { t: "Ce explicație de politică publică adaugi tu?", size: 14, color: c.black }
  ]);
  const s = rText(slide, p.text, rect, { size: 14, name: RADUU_NAMES.commentary }, c);
  return { shape: s, spans: p.spans };
}

async function raduuInsertSpace(layout) {
  return PowerPoint.run(async (ctx) => {
    const slide = await raduuSelectedSlide(ctx);
    const c = raduuConfig();
    const viz = await raduuNextViz(ctx);
    const H = c.B - c.T, made = [];
    if (layout === "full") {
      made.push(raduuSpace(slide, viz, { left: c.L, top: c.T, width: c.RR - c.L, height: H }, c));
    } else if (layout === "two") {
      const w = (c.RR - c.L - c.GAP) / 2;
      made.push(raduuSpace(slide, viz, { left: c.L, top: c.T, width: w, height: H }, c));
      made.push(raduuSpace(slide, viz + 1, { left: c.MID + c.GAP / 2, top: c.T, width: w, height: H }, c));
    } else { // side
      made.push(raduuSpace(slide, viz, { left: c.L, top: c.T, width: c.CH_R - c.L, height: H }, c));
      made.push(raduuCommentary(slide, c, { left: c.TX_L, top: c.T, width: c.RR - c.TX_L, height: H }));
    }
    await ctx.sync();
    made.forEach((m) => rSpans(m.shape, m.spans));
    await ctx.sync();
  });
}

/* ---------- small elements on the current slide (ptc.py callout / marker / dots) ---------- */

async function raduuAccent(ctx, slide) {
  const c = raduuConfig();
  if (!raduuSupports("1.10") || !slide) return c.accent;
  try {
    const r = slide.themeColorScheme.getThemeColor("Accent1");
    await ctx.sync();
    const v = String(r.value || "").replace(/^#?/, "#");
    return /^#[0-9a-f]{6}$/i.test(v) ? v.toUpperCase() : c.accent;
  } catch (e) { return c.accent; }
}

/* Callout box as in decks #022/#027/#034: no fill, thin dashed outline (red = main point, grey = side note). */
async function raduuInsertCallout(kind) {
  return PowerPoint.run(async (ctx) => {
    const slide = await raduuSelectedSlide(ctx);
    const c = raduuConfig();
    const accent = await raduuAccent(ctx, slide);
    const red = kind !== "method";
    const raw = red ? "**Ideea principală:** ==00,0%== față de anul de bază, cu valoarea absolută."
                    : "Notă de metodă: ce trebuie să știe cititorul despre serie.";
    const p = raduuParseMarkup(raw, Object.assign({}, c, { accent: accent })) || { text: raw, spans: [] };
    const s = rText(slide, p.text, { left: c.CH_R - 262, top: c.T + 12, width: 250, height: 44 },
      { size: 11, color: c.black, inset: 7.2, name: red ? "Caseta explicativa" : "Caseta explicativa (metoda)" }, c);
    s.textFrame.topMargin = 3.6; s.textFrame.bottomMargin = 3.6;
    s.textFrame.autoSizeSetting = "AutoSizeShapeToFitText";
    s.lineFormat.visible = true;
    s.lineFormat.color = red ? accent : c.mid;
    s.lineFormat.weight = 0.75;
    s.lineFormat.dashStyle = "Dash";
    await ctx.sync();
    rSpans(s, p.spans);
    await ctx.sync();
  });
}

/* Turning-point marker: vertical dashed dark line + small grey label to its right. */
async function raduuInsertMarker() {
  return PowerPoint.run(async (ctx) => {
    const slide = await raduuSelectedSlide(ctx);
    const c = raduuConfig();
    const x = Math.round(c.L + (c.CH_R - c.L) * 0.55);
    const ln = slide.shapes.addLine("Straight", { left: x, top: c.T + 16, width: 0, height: c.B - c.T - 40 });
    ln.lineFormat.color = c.dark; ln.lineFormat.weight = 1; ln.lineFormat.dashStyle = "Dash";
    ln.name = "Marcaj - linie";
    rText(slide, "Anul: decizia și efectul ei", { left: x + 4.7, top: c.T + 16, width: 185, height: 33 },
      { size: 11, color: c.dark, name: "Marcaj - eticheta" }, c);
    await ctx.sync();
  });
}

/* Traffic-light legend: green / orange / red dots with labels (the {pos} {neu} {neg} cells). */
async function raduuInsertDots() {
  return PowerPoint.run(async (ctx) => {
    const slide = await raduuSelectedSlide(ctx);
    const c = raduuConfig();
    const items = [["#3E9B5B", "în creștere"], ["#FFA630", "stagnare"], ["#ED324F", "în scădere"]];
    let x = c.L;
    const y = c.B - 22;
    items.forEach(([col, label]) => {
      const d = slide.shapes.addGeometricShape("Ellipse", { left: x, top: y + 3, width: 10, height: 10 });
      d.fill.setSolidColor(col); d.lineFormat.visible = false; d.name = "Bulina " + label;
      rText(slide, label, { left: x + 14, top: y, width: 90, height: 16 }, { size: 11, color: c.black, name: "Bulina - eticheta" }, c);
      x += 120;
    });
    await ctx.sync();
  });
}

/* Renumber the think-cell spaces Viz 1..n in slide order (top-left first on each slide). */
async function raduuRenumberViz() {
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides;
    slides.load("items");
    await ctx.sync();
    slides.items.forEach((s) => s.shapes.load("items/name,items/left,items/top,items/type"));
    await ctx.sync();
    let n = 0;
    const touched = [];
    slides.items.forEach((s) => {
      s.shapes.items.filter((sh) => /^Spatiu think-cell Viz /.test(sh.name || ""))
        .sort((a, b) => (a.left - b.left) || (a.top - b.top))
        .forEach((sh) => { n++; sh.name = RADUU_NAMES.chartPrefix + " " + n + " (de sters)"; sh.textFrame.textRange.load("text"); touched.push([sh, n]); });
    });
    await ctx.sync();
    touched.forEach(([sh, k]) => {
      const t = sh.textFrame.textRange.text || "";
      if (!/^think-cell: Viz\. \S+/.test(t)) return;
      const end = t.search(/[\r\n\v]/);
      sh.textFrame.textRange.getSubstring(0, end < 0 ? t.length : end).text = "think-cell: Viz. " + k;
    });
    await ctx.sync();
    return n;
  });
}

/* Working boxes left in the deck: writing directions, and optionally empty think-cell spaces. */
async function raduuFindWorkBoxes(includeSpaces) {
  const slides = await raduuReadSlides(false);
  const out = [];
  slides.forEach((sl) => sl.shapes.forEach((sh) => {
    if (sh.name === RADUU_NAMES.direction || (includeSpaces && /^Spatiu think-cell Viz /.test(sh.name)))
      out.push({ slideId: sl.id, slideIndex: sl.index, shapeId: sh.id, name: sh.name });
  }));
  return out;
}

async function raduuDeleteShapes(list) {
  return PowerPoint.run(async (ctx) => {
    list.forEach((x) => ctx.presentation.slides.getItem(x.slideId).shapes.getItem(x.shapeId).delete());
    await ctx.sync();
    return list.length;
  });
}

/* Decimal point → Romanian comma in the selected text (3.5% → 3,5%), thousands untouched. */
async function raduuCommaDecimals() {
  if (!raduuSupports("1.5")) throw new Error("PowerPoint-ul tău nu permite încă lucrul cu textul selectat (PowerPointApi 1.5).");
  return PowerPoint.run(async (ctx) => {
    const tr = ctx.presentation.getSelectedTextRange();
    tr.load("text");
    await ctx.sync();
    if (!tr.text) throw new Error("Selectează mai întâi textul.");
    const fixed = tr.text.replace(/(\d)\.(\d{1,2})(?!\d)/g, "$1,$2");
    if (fixed !== tr.text) { tr.text = fixed; await ctx.sync(); }
    return fixed !== tr.text;
  });
}

/* ---------- library slides (built with ptc.py on ppr_template.pptx) ---------- */

const RADUU_SLIDES = {
  chart_full: "Grafic întreg", chart_side: "Grafic + comentariu", chart_two: "Două grafice",
  rezumat: "Rezumat (coloane)", questions_aim: "Întrebări", questions_open: "Întrebări deschise",
  conclusions: "Concluzii (chevron)", narrative: "Narativ + cifră", stats: "Trei cifre",
  process: "Mecanism (pași)", phases: "Etape", tree: "Arbore", timeline: "Cronologie",
  table: "Tabel", matrix: "Matrice", section: "Capitol (divider)", method: "Metodologie",
  kit_elemente: "Kit: casete, marcaj, marcaje în text", kit_buline: "Kit: tabel cu buline"
};

async function raduuFetchBase64(url) {
  const res = await fetch(url, { cache: "no-cache" });
  if (!res.ok) throw new Error("Nu găsesc " + url + " (" + res.status + ")");
  const buf = new Uint8Array(await res.arrayBuffer());
  let bin = "";
  for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
  return btoa(bin);
}

async function raduuInsertSlide(name) {
  if (!RADUU_SLIDES[name]) throw new Error("Tip de slide necunoscut: " + name);
  const b64 = await raduuFetchBase64(raduuBaseUrl() + "../slides/" + name + ".pptx");
  return PowerPoint.run(async (ctx) => {
    const opts = { formatting: raduuConfig().formatting };
    try { const s = await raduuSelectedSlide(ctx); opts.targetSlideId = s.id; } catch (e) { /* no selection: PowerPoint inserts at the start */ }
    ctx.presentation.insertSlidesFromBase64(b64, opts);
    await ctx.sync();
  });
}

/* ---------- text helpers ---------- */

async function raduuSelectedFont(apply) {
  if (!raduuSupports("1.5")) throw new Error("PowerPoint-ul tău nu permite încă lucrul cu textul selectat (PowerPointApi 1.5). Actualizează Office.");
  return PowerPoint.run(async (ctx) => {
    const tr = ctx.presentation.getSelectedTextRange();
    tr.load("text");
    tr.font.load("color,bold,underline");
    await ctx.sync();
    if (!tr.text) throw new Error("Selectează mai întâi textul.");
    apply(tr.font, raduuConfig());
    await ctx.sync();
  });
}

function raduuToggleRed() {
  return raduuSelectedFont((f, c) => {
    const on = (f.color || "").toUpperCase() === c.accent.toUpperCase();
    f.color = on ? c.black : c.accent;
    f.bold = !on;
  });
}

function raduuToggleUnderline() {
  return raduuSelectedFont((f) => { f.underline = f.underline === "Single" ? "None" : "Single"; });
}

/* ==red bold==, __underline__, **bold** → formatting (markers removed). Returns {text, spans} or null. */
function raduuParseMarkup(text, c) {
  if (!/==[^=]+==|__[^_]+__|\*\*[^*]+\*\*/.test(text)) return null;
  let out = "", spans = [], i = 0;
  const re = /==([^=]+)==|__([^_]+)__|\*\*([^*]+)\*\*/g;
  let m;
  while ((m = re.exec(text))) {
    out += text.slice(i, m.index);
    const inner = m[1] || m[2] || m[3];
    const sp = { start: out.length, length: inner.length };
    if (m[1]) { sp.color = c.accent; sp.bold = true; } else if (m[2]) { sp.underline = true; } else { sp.bold = true; }
    spans.push(sp);
    out += inner;
    i = re.lastIndex;
  }
  out += text.slice(i);
  return { text: out, spans: spans };
}

async function raduuApplyMarkup() {
  return PowerPoint.run(async (ctx) => {
    const c = raduuConfig();
    let shapes = null;
    if (raduuSupports("1.5")) {
      const sel = ctx.presentation.getSelectedShapes();
      sel.load("items/type");
      await ctx.sync();
      if (sel.items.length) shapes = sel.items;
    }
    if (!shapes) {
      const slide = await raduuSelectedSlide(ctx);
      slide.shapes.load("items/type");
      await ctx.sync();
      shapes = slide.shapes.items;
    }
    shapes = shapes.filter((s) => ["GeometricShape", "TextBox", "Placeholder"].indexOf(s.type) >= 0);
    shapes.forEach((s) => s.textFrame.textRange.load("text"));
    await ctx.sync();
    const todo = [];
    shapes.forEach((s) => {
      const r = raduuParseMarkup(s.textFrame.textRange.text || "", c);
      if (r) { s.textFrame.textRange.text = r.text; todo.push([s, r.spans]); }
    });
    await ctx.sync();
    todo.forEach(([s, spans]) => rSpans(s, spans));
    await ctx.sync();
    return todo.length;
  });
}

const RADUU_DIRECTION_TEXT =
  "✎ Direcție de scriere\n" +
  "• Care e ideea pe care o duce slide-ul?\n" +
  "• Ce cifră o susține cel mai bine (cu valoarea absolută)?\n" +
  "• Ce explicație de politică publică adaugi?";

async function raduuInsertDirection(text) {
  return PowerPoint.run(async (ctx) => {
    const slide = await raduuSelectedSlide(ctx);
    const c = raduuConfig();
    const s = rText(slide, text || RADUU_DIRECTION_TEXT,
      { left: c.TX_L, top: c.T + 150, width: c.RR - c.TX_L, height: 160 },
      { size: 11, italic: true, color: "#7A5C00", inset: 6, name: RADUU_NAMES.direction }, c);
    s.fill.setSolidColor("#FFF6D6");
    s.lineFormat.visible = true;
    s.lineFormat.color = "#E0B400";
    s.lineFormat.weight = 0.75;
    s.lineFormat.dashStyle = "Dash";
    await ctx.sync();
  });
}

async function raduuInsertSource() {
  return PowerPoint.run(async (ctx) => {
    const slide = await raduuSelectedSlide(ctx);
    const c = raduuConfig();
    slide.shapes.load("items/id,items/name,items/type");
    await ctx.sync();
    const texty = slide.shapes.items.filter((s) => ["GeometricShape", "TextBox", "Placeholder"].indexOf(s.type) >= 0);
    texty.forEach((s) => s.textFrame.textRange.load("text"));
    await ctx.sync();
    const existing = texty.find((s) => /^\s*(Sursă|Sursa|Source)\s*:/i.test(s.textFrame.textRange.text || ""));
    if (existing) {
      if (raduuSupports("1.5")) { slide.setSelectedShapes([existing.id]); await ctx.sync(); }
      return "exists";
    }
    rText(slide, "Sursă: … (cod), calculele autorului", { left: c.L, top: c.footY, width: (c.RR - c.L) * 0.5, height: c.footH },
      { size: 8, color: c.mid, name: RADUU_NAMES.source }, c);
    await ctx.sync();
    return "added";
  });
}

/* ---------- reading slides (export, checks, Claude) ---------- */

const RADUU_TEXT_TYPES = ["GeometricShape", "TextBox", "Placeholder"];

async function raduuReadSlides(onlySelected) {
  return PowerPoint.run(async (ctx) => {
    const all = ctx.presentation.slides;
    all.load("items/id");
    const coll = onlySelected ? ctx.presentation.getSelectedSlides() : all;
    coll.load("items/id");
    await ctx.sync();
    const order = all.items.map((s) => s.id);
    coll.items.forEach((s) => s.shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height"));
    await ctx.sync();
    const texty = [];
    const ph18 = raduuSupports("1.8");
    coll.items.forEach((s) => s.shapes.items.forEach((sh) => {
      if (RADUU_TEXT_TYPES.indexOf(sh.type) >= 0) {
        sh.textFrame.textRange.load("text");
        sh.textFrame.textRange.font.load("name,size");
        texty.push(sh);
      }
      if (sh.type === "Placeholder" && ph18) sh.placeholderFormat.load("type");
    }));
    await ctx.sync();
    return coll.items.map((s) => {
      const shapes = s.shapes.items.map((sh) => {
        const t = texty.indexOf(sh) >= 0;
        let ph = "";
        try { ph = sh.type === "Placeholder" && ph18 ? sh.placeholderFormat.type : ""; } catch (e) { ph = ""; }
        return {
          id: sh.id, name: sh.name || "", type: sh.type, ph: ph,
          left: sh.left, top: sh.top, width: sh.width, height: sh.height,
          text: t ? (sh.textFrame.textRange.text || "") : "",
          font: t ? sh.textFrame.textRange.font.name : undefined,
          size: t ? sh.textFrame.textRange.font.size : undefined
        };
      });
      let title = shapes.find((x) => /^(Title|CenterTitle)$/.test(x.ph) && x.text.trim());
      if (!title) title = shapes.filter((x) => x.text.trim() && x.top < 100 && !/^(Sursă|Sursa|Source)\s*:/.test(x.text)).sort((p, q) => p.top - q.top)[0];
      return { id: s.id, index: order.indexOf(s.id) + 1, title: title ? title.text.trim() : "", titleId: title ? title.id : null, shapes: shapes };
    });
  });
}

function raduuOneLine(t) { return t.replace(/\r\n|\r|\n|\v/g, " / ").replace(/\s+/g, " ").trim(); }

function raduuSlideToMarkdown(sl) {
  const lines = ["## Slide " + sl.index + (sl.title ? " · " + raduuOneLine(sl.title) : "")];
  sl.shapes.slice().sort((p, q) => (p.top - q.top) || (p.left - q.left)).forEach((sh) => {
    if (sh.id === sl.titleId) return;
    const viz = sh.name.match(/^Spatiu think-cell Viz (\S+)/);
    if (viz) { lines.push("- [Spațiu think-cell: Viz " + viz[1] + "]"); return; }
    if (sh.type === "Chart" || sh.type === "Image" || sh.type === "Table" || sh.type === "Group") {
      lines.push("- [" + ({ Chart: "Grafic", Image: "Imagine", Table: "Tabel", Group: "Grup" })[sh.type] + (sh.name ? ": " + sh.name : "") + "]");
      return;
    }
    const t = sh.text.trim();
    if (!t || /^\d+$/.test(t)) return;
    const tag = sh.name === RADUU_NAMES.direction ? "[Direcție de scriere] " : "";
    lines.push("- " + tag + raduuOneLine(t));
  });
  return lines.join("\n");
}

function raduuCheckSlide(sl, c) {
  const issues = [];
  const fonts = c.fonts.split(",").map((x) => x.trim()).filter(Boolean);
  let words = 0;
  sl.shapes.forEach((sh) => {
    const label = sh.name || sh.type;
    const isFoot = /^(Sursă|Sursa|Source)\s*:/.test(sh.text.trim()) || /Footer|SlideNumber|Date/.test(sh.ph);
    if (sh.left < c.L - 1.5 || sh.left + sh.width > c.RR + 1.5) issues.push("„" + label + "” iese din ghidajele laterale.");
    if (!isFoot && sh.id !== sl.titleId && sh.text.trim() && sh.top + sh.height > c.B + 2) issues.push("„" + label + "” coboară sub ghidajul de jos al conținutului.");
    if (sh.font && fonts.length && fonts.indexOf(sh.font) < 0 && !/^\+m[nj]-/.test(sh.font)) issues.push("„" + label + "” folosește fontul " + sh.font + " (șablonul: " + fonts.join(" / ") + ").");
    if (sh.size && sh.size < 8) issues.push("„" + label + "” are text sub 8 pt.");
    const t = sh.text;
    if (sh.name !== RADUU_NAMES.direction && RADUU_PLACEHOLDER_RE.test(t)) issues.push("„" + label + "” are încă text de umplutură.");
    if (/—/.test(t)) issues.push("„" + label + "” are linie de pauză (—): folosește virgulă, paranteze sau cratimă.");
    if (/grafic(ul)? (de mai sus |de alături )?(arată|prezintă|ilustrează)/i.test(t)) issues.push("„" + label + "” spune „graficul arată”: comentează cifrele direct.");
    if (/\b\d+\.\d+\s?%|\b\d{1,3}\.\d{1,2}\b(?!\.\d)/.test(t) && !/\b\d{1,3}\.\d{3}\b/.test(t)) issues.push("„" + label + "” pare să aibă punct zecimal: folosește virgula (3,5%).");
    if (/->|→/.test(t)) issues.push("„" + label + "” folosește săgeți în text.");
    if (!isFoot && sh.name !== RADUU_NAMES.direction && sh.id !== sl.titleId) words += (t.match(/\S+/g) || []).length;
  });
  if (!sl.title) issues.push("Slide-ul nu are titlu: titlul e ideea principală, cu cifrele ei.");
  else if (!/\d/.test(sl.title)) issues.push("Titlul nu are nicio cifră: în deck-urile tale titlul poartă constatarea și cifra ei.");
  if (!sl.shapes.some((s) => /^(Sursă|Sursa|Source)\s*:/.test(s.text.trim()))) issues.push("Lipsește sursa (Sursă: …, calculele autorului).");
  if (words > 170) issues.push(words + " de cuvinte în corpul slide-ului: verifică dacă e un singur mesaj.");
  if (sl.shapes.some((s) => s.name === RADUU_NAMES.direction)) issues.push("Mai sunt direcții de scriere de înlocuit cu textul tău.");
  if (sl.shapes.some((s) => /^Spatiu think-cell Viz/.test(s.name))) issues.push("Spațiul think-cell e încă acolo (graficul nu e pus sau caseta nu e ștearsă).");
  return issues;
}

/* Set the title text; accent part in red (the template's title style). */
async function raduuSetTitle(slideId, shapeId, accent, rest) {
  return PowerPoint.run(async (ctx) => {
    const c = raduuConfig();
    const sh = ctx.presentation.slides.getItem(slideId).shapes.getItem(shapeId);
    const tr = sh.textFrame.textRange;
    tr.text = accent + rest;
    await ctx.sync();
    tr.font.color = c.black;
    rSpans(sh, [{ start: 0, length: accent.length, color: c.accent }]);
    await ctx.sync();
  });
}

/* ---------- Claude ---------- */

async function raduuAskClaude(system, user, maxTokens) {
  const c = raduuConfig();
  if (typeof RaduuVault === "undefined") throw new Error("Cheia API e disponibilă doar în panoul Raduu.");
  const key = RaduuVault.key();
  if (!key) throw new Error("Cheia API e blocată: deschide Setări și introdu PIN-ul.");
  const res = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    credentials: "omit",
    referrerPolicy: "no-referrer",
    headers: {
      "content-type": "application/json",
      "x-api-key": key,
      "anthropic-version": "2023-06-01",
      "anthropic-dangerous-direct-browser-access": "true"
    },
    body: JSON.stringify({ model: c.model, max_tokens: maxTokens || 1500, system: system, messages: [{ role: "user", content: user }] })
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error((data.error && data.error.message) || ("Eroare API " + res.status));
  return (data.content || []).filter((b) => b.type === "text").map((b) => b.text).join("");
}

function raduuParseJSON(text) {
  const m = text.match(/\{[\s\S]*\}/);
  if (!m) throw new Error("Răspuns neașteptat de la Claude.");
  return JSON.parse(m[0]);
}

const RADUU_STYLE = [
  "You help Radu-Ioan Stochița (labour and public policy analyst, CNS Cartel ALFA) with slides from his 'Public policy research' decks.",
  "House style:",
  "- One finding per slide. The title IS the finding with its figures, usually two clauses joined by a semicolon: the level now, then the change over time.",
  "- The red accent part at the start of the title is often a framing phrase ending in a colon, then the evidence; otherwise the accent part is the subject.",
  "- Absolute counts alongside shares ('doar 32 (0,2%) din cabinete'), changes in parentheses '(+91,8%)', extremes by name.",
  "- Romanian number style: comma decimals, dot thousands, real minus sign, 'pp' with a space, 'mld lei'.",
  "- Direct, critical tone from a union and public-health standpoint; no decorative language, no hedging.",
  "- Never em dashes (use commas, parentheses or hyphens). Never 'graficul arată': talk about the figures directly.",
  "- Use ONLY figures that appear in the slide content given. Never invent a figure, a cause or a source.",
  "- Causes and policy explanations are Radu's to write: do not supply them.",
  "- Answer in the language of the slide (usually Romanian, correct diacritics ș ț ă â î).",
  "Reply with JSON only, no preamble."
].join("\n");

function raduuSlideBrief(sl) {
  return "Current title: " + (sl.title ? raduuOneLine(sl.title) : "(none)") + "\n\nSlide content:\n" + raduuSlideToMarkdown(sl);
}
