/* Raduu task pane. All text coming from slides, notes or Claude is inserted with textContent / esc(), never as HTML. */

const $ = (s) => document.querySelector(s);
const esc = (t) => String(t == null ? "" : t).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch]);

function show(view) {
  document.querySelectorAll("nav button").forEach((b) => b.classList.toggle("on", b.dataset.v === view));
  document.querySelectorAll("main section").forEach((s) => s.classList.toggle("on", s.id === "v-" + view));
  if (view === "colors") Colors.refresh();
  if (view === "zk") Zk.status();
}
function busy(el, text) { el.innerHTML = '<p class="muted">' + esc(text || "Lucrez…") + "</p>"; }
function fail(el, e) { el.innerHTML = '<p class="err">' + esc(e && e.message ? e.message : e) + "</p>"; }
async function copyText(t) {
  try { await navigator.clipboard.writeText(t); return true; }
  catch (e) {
    const ta = document.createElement("textarea"); ta.value = t; document.body.appendChild(ta); ta.select();
    const ok = document.execCommand("copy"); ta.remove(); return ok;
  }
}
function download(blob, name) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob); a.download = name; a.rel = "noopener";
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}
async function currentSlide() {
  const s = await raduuReadSlides(true);
  if (!s.length) throw new Error("Selectează mai întâi un slide.");
  return s[0];
}
function deckName() {
  try {
    const n = decodeURIComponent(Office.context.document.url || "").split(/[\\/]/).pop().replace(/\.pptx?$/i, "");
    if (n) return n;
  } catch (e) { /* unsaved deck */ }
  return "deck";
}
function dateTag() {
  const d = new Date(), m = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][d.getMonth()];
  return d.getDate() + m + d.getFullYear();
}

/* ---------- vault / lock ---------- */

function lockLabel() {
  $("#lock").textContent = !RaduuVault.hasKey() ? "fără cheie API" : RaduuVault.unlocked() ? "🔓 deblocat · blochează" : "🔒 blocat";
}
/* Resolves once the key is unlocked; renders a PIN prompt in `el` if needed. */
function ensureUnlocked(el) {
  if (RaduuVault.unlocked()) return Promise.resolve();
  if (!RaduuVault.hasKey()) { show("settings"); return Promise.reject(new Error("Adaugă întâi cheia API în Setări.")); }
  return new Promise((resolve) => {
    el.innerHTML = '<div class="card"><label for="pin-q">PIN pentru cheia API</label><input id="pin-q" type="password" autocomplete="off" />' +
      '<button class="btn primary" id="pin-go">Deblochează</button><p class="err" id="pin-err"></p></div>';
    const go = async () => {
      try { await RaduuVault.unlock($("#pin-q").value); lockLabel(); el.innerHTML = ""; resolve(); }
      catch (e) { $("#pin-err").textContent = e.message; }
    };
    $("#pin-go").onclick = go;
    $("#pin-q").onkeydown = (ev) => { if (ev.key === "Enter") go(); };
    $("#pin-q").focus();
  });
}

function renderVault() {
  const v = $("#vault");
  if (!RaduuVault.hasKey()) {
    v.innerHTML = '<label for="k-key">Cheia API (sk-ant-…)</label><input id="k-key" type="password" autocomplete="off" />' +
      '<div class="grid2"><div><label for="k-pin">PIN (min. 6)</label><input id="k-pin" type="password" autocomplete="off" /></div>' +
      '<div><label for="k-pin2">PIN din nou</label><input id="k-pin2" type="password" autocomplete="off" /></div></div>' +
      '<button class="btn primary" id="k-save">Criptează și salvează</button><p class="err" id="k-err"></p>';
    $("#k-save").onclick = async () => {
      try {
        if ($("#k-pin").value !== $("#k-pin2").value) throw new Error("PIN-urile nu coincid.");
        await RaduuVault.save($("#k-key").value.trim(), $("#k-pin").value);
        renderVault(); lockLabel();
      } catch (e) { $("#k-err").textContent = e.message; }
    };
  } else if (!RaduuVault.unlocked()) {
    v.innerHTML = '<label for="u-pin">PIN</label><input id="u-pin" type="password" autocomplete="off" />' +
      '<div class="row"><button class="btn primary" id="u-go">Deblochează</button><button class="btn danger" id="u-forget">Șterge cheia</button></div><p class="err" id="u-err"></p>';
    const go = async () => { try { await RaduuVault.unlock($("#u-pin").value); renderVault(); lockLabel(); } catch (e) { $("#u-err").textContent = e.message; } };
    $("#u-go").onclick = go;
    $("#u-pin").onkeydown = (ev) => { if (ev.key === "Enter") go(); };
    $("#u-forget").onclick = () => { RaduuVault.forget(); renderVault(); lockLabel(); };
  } else {
    v.innerHTML = '<div class="card ok">Cheia e deblocată în acest panou.</div>' +
      '<div class="row"><button class="btn" id="l-lock">Blochează acum</button><button class="btn danger" id="l-forget">Șterge cheia</button></div>';
    $("#l-lock").onclick = () => { RaduuVault.lock(); renderVault(); lockLabel(); };
    $("#l-forget").onclick = () => { RaduuVault.forget(); renderVault(); lockLabel(); };
  }
}

/* ---------- Claude ---------- */

const AI = {
  async title(out) {
    const sl = await currentSlide();
    if (!sl.titleId) throw new Error("Nu găsesc titlul slide-ului.");
    const r = raduuParseJSON(await raduuAskClaude(RADUU_STYLE,
      raduuSlideBrief(sl) + "\n\nTask: propose 3 alternative titles for this slide in Radu's style, each stating the slide's main finding with its figures. " +
      "Split each title into 'accent' (the red part: a framing phrase ending in ': ' or the subject followed by a space) and 'rest'. " +
      "Keep each title under 30 words. If the slide has no figures yet, say so in 'note' and put '…' where the figure goes. " +
      'JSON: {"titles":[{"accent":"...","rest":"..."}],"note":"..."}'));
    out.innerHTML = (r.titles || []).map((t, i) => '<div class="opt" data-i="' + i + '"><span class="a">' + esc(t.accent) + "</span>" + esc(t.rest) + "</div>").join("") +
      (r.note ? '<p class="muted">' + esc(r.note) + "</p>" : "");
    out.querySelectorAll(".opt").forEach((el) => el.onclick = async () => {
      const t = r.titles[+el.dataset.i];
      try { await raduuSetTitle(sl.id, sl.titleId, String(t.accent), String(t.rest)); el.style.borderColor = "#3E9B5B"; } catch (e) { fail(out, e); }
    });
  },

  async message(out) {
    const sl = await currentSlide();
    const r = raduuParseJSON(await raduuAskClaude(RADUU_STYLE,
      raduuSlideBrief(sl) + "\n\nTask: does this slide carry exactly one message? State the message it actually carries in one sentence, " +
      "list competing messages, list concrete items to cut or move, and say whether the title states that message. " +
      'JSON: {"one_message":true,"message":"...","competing":["..."],"cut":["..."],"title_ok":true,"title_comment":"..."}'));
    const list = (h, xs) => (xs && xs.length ? "<b>" + h + "</b><ul>" + xs.map((x) => "<li>" + esc(x) + "</li>").join("") + "</ul>" : "");
    out.innerHTML = '<div class="card' + (r.one_message ? " ok" : "") + '"><b>' + (r.one_message ? "Un singur mesaj" : "Mai multe mesaje") + "</b><br>" + esc(r.message) + "</div>" +
      list("Mesaje concurente", r.competing) + list("De tăiat sau mutat", r.cut) +
      '<div class="card' + (r.title_ok ? " ok" : "") + '"><b>Titlul</b><br>' + esc(r.title_comment || (r.title_ok ? "Spune mesajul." : "Nu spune mesajul.")) + "</div>";
  },

  async directions(out) {
    const sl = await currentSlide();
    const r = raduuParseJSON(await raduuAskClaude(RADUU_STYLE,
      raduuSlideBrief(sl) + "\n\nTask: give Radu 3-4 writing directions for this slide's commentary: short questions or prompts pointing him to " +
      "which figure to use (turning-point year, peak versus now, extremes by name, absolute count next to the share) and where his own policy explanation goes. " +
      'Do NOT write the commentary and do not supply causes. Each under 20 words. JSON: {"directions":["..."]}'));
    const list = (r.directions || []).slice(0, 4).map(String);
    out.innerHTML = "<ul>" + list.map((x) => "<li>" + esc(x) + "</li>").join("") + '</ul><button class="btn primary" id="dir-put">Pune-le pe slide</button>';
    $("#dir-put").onclick = async () => {
      try { await raduuInsertDirection("✎ Direcție de scriere\n" + list.map((x) => "• " + x).join("\n")); $("#dir-put").textContent = "Adăugat pe slide"; }
      catch (e) { fail(out, e); }
    };
  },

  async proof(out) {
    const sl = await currentSlide();
    const r = raduuParseJSON(await raduuAskClaude(RADUU_STYLE,
      raduuSlideBrief(sl) + "\n\nTask: proofread the slide text. Flag only real problems: spelling and diacritics, grammar and agreement, " +
      "doubled or missing words, number style (comma decimals, dot thousands, real minus sign, 'pp' with a space, 'de 3,7 ori' not '3,7x', 'mld' without a dot), " +
      "em dashes, 'graficul arată', arithmetic that does not add up on the slide. Keep his wording; never rewrite whole sentences or add content. " +
      'JSON: {"fixes":[{"find":"exact text on slide","replace":"corrected text","why":"short reason"}],"ok":true}', 1800));
    const fx = r.fixes || [];
    out.innerHTML = !fx.length ? '<div class="card ok">Nicio problemă găsită.</div>' :
      fx.map((f) => '<div class="card"><s>' + esc(f.find) + "</s> → <b>" + esc(f.replace) + '</b><br><span class="muted">' + esc(f.why) + "</span></div>").join("") +
      '<p class="muted">Propuneri doar: corectează în slide ce consideri.</p>';
  },

  async story(out) {
    const slides = await raduuReadSlides(false);
    const titles = slides.map((s) => s.index + ". " + (s.title ? raduuOneLine(s.title) : "(fără titlu)"));
    const r = raduuParseJSON(await raduuAskClaude(RADUU_STYLE,
      "Slide titles of the whole deck, in order:\n" + titles.join("\n") + "\n\nTask: read the titles alone, in order. Do they tell the whole story with its numbers? " +
      "Say what the story is in two sentences, then list gaps (a step missing between two slides), titles that are labels instead of findings, " +
      'titles without a figure, and order problems. Do not rewrite titles. JSON: {"story":"...","gaps":["..."],"labels":[3],"no_figure":[5],"order":["..."]}', 1500));
    const nums = (xs) => (xs || []).map((n) => esc(n)).join(", ") || "niciunul";
    out.innerHTML = '<div class="card ok"><b>Povestea</b><br>' + esc(r.story) + "</div>" +
      "<b>Goluri</b><ul>" + (r.gaps || []).map((x) => "<li>" + esc(x) + "</li>").join("") + "</ul>" +
      "<p><b>Titluri-etichetă:</b> " + nums(r.labels) + "<br><b>Titluri fără cifră:</b> " + nums(r.no_figure) + "</p>" +
      ((r.order || []).length ? "<b>Ordine</b><ul>" + r.order.map((x) => "<li>" + esc(x) + "</li>").join("") + "</ul>" : "") +
      "<details><summary>Titlurile</summary><ul>" + titles.map((t) => "<li>" + esc(t) + "</li>").join("") + "</ul></details>";
  }
};

async function runAI(name) {
  const out = $("#ai-out");
  show("claude");
  try { await ensureUnlocked(out); busy(out, "Întreb Claude…"); await AI[name](out); }
  catch (e) { fail(out, e); }
}

/* ---------- ZK ---------- */

const Zk = {
  hits: [],
  async status() {
    const m = await RaduuZK.meta().catch(() => null);
    if (m && !RaduuZK.count()) await RaduuZK.load().catch(() => 0);
    $("#zk-status").textContent = m ? RaduuZK.count() + " notițe locale, importate pe " + new Date(m.date).toLocaleDateString("ro-RO") + "."
      : "Încă nu ai importat notițele. În Bear: selectează toate notițele → File → Export Notes → Markdown, apoi „Importă exportul Bear” și alege dosarul.";
  },
  async search() {
    const res = $("#zk-results"); $("#zk-out").innerHTML = "";
    try {
      if (!RaduuZK.count()) await RaduuZK.load();
      if (!RaduuZK.count()) throw new Error("Importă întâi exportul Bear.");
      const sl = await currentSlide();
      const q = [sl.title, sl.title, sl.shapes.map((s) => s.text).join(" "), $("#zk-extra").value].join(" ");
      Zk.hits = RaduuZK.search(q, 10);
      Zk.slide = sl;
      if (!Zk.hits.length) { res.innerHTML = '<p class="muted">Nicio notiță potrivită. Adaugă cuvinte în plus.</p>'; return; }
      res.innerHTML = Zk.hits.map((n, i) => '<div class="note"><label class="inline"><input type="checkbox" data-i="' + i + '"' + (i < 4 ? " checked" : "") + "> " +
        esc(n.title) + "</label><p>" + esc((n.take || n.key || n.text).slice(0, 180)) + "…</p></div>").join("") +
        '<button class="btn primary" id="zk-go">Puncte de discuție din notițele bifate</button>';
      $("#zk-go").onclick = Zk.points;
    } catch (e) { fail(res, e); }
  },
  async points() {
    const out = $("#zk-out");
    const picked = Array.from(document.querySelectorAll("#zk-results input:checked")).map((c) => Zk.hits[+c.dataset.i]);
    if (!picked.length) return fail(out, "Bifează cel puțin o notiță.");
    try {
      await ensureUnlocked(out);
      busy(out, "Claude pregătește punctele…");
      const r = await RaduuZK.talkingPoints(raduuSlideBrief(Zk.slide), picked);
      const pts = (r.points || []).map((p) => "• " + String(p.text) + ((p.notes || []).length && !/\]\s*$/.test(p.text) ? " [" + p.notes.join("; ") + "]" : ""));
      const text = pts.join("\n") + (r.bridge ? "\n→ " + r.bridge : "");
      out.innerHTML = '<div class="card ok"><ul>' + pts.map((p) => "<li>" + esc(p.replace(/^• /, "")) + "</li>").join("") + "</ul>" +
        (r.bridge ? '<p class="muted">→ ' + esc(r.bridge) + "</p>" : "") + '</div><button class="btn primary" id="zk-copy">Copiază pentru notițele slide-ului</button>' +
        '<p class="muted">PowerPoint nu lasă add-in-urile să scrie în notițe: lipește cu ⌘V în panoul Notes de sub slide.</p>';
      $("#zk-copy").onclick = async () => { $("#zk-copy").textContent = (await copyText(text)) ? "Copiat" : "Nu am putut copia"; };
    } catch (e) { fail(out, e); }
  }
};

/* ---------- deck tools ---------- */

async function runCheck(all) {
  const out = $("#check-out");
  show("deck"); busy(out);
  try {
    const c = raduuConfig(), slides = await raduuReadSlides(!all);
    let html = "", clean = 0;
    slides.forEach((sl) => {
      const issues = raduuCheckSlide(sl, c);
      if (!issues.length) { clean++; if (!all) html += '<div class="card ok"><b>Slide ' + sl.index + "</b>: totul în regulă.</div>"; return; }
      html += '<div class="card"><b>Slide ' + sl.index + "</b>" + (sl.title ? " · " + esc(raduuOneLine(sl.title).slice(0, 80)) : "") +
        "<ul>" + issues.map((i) => "<li>" + esc(i) + "</li>").join("") + "</ul></div>";
    });
    if (all) html = '<p class="muted">' + clean + " din " + slides.length + " slide-uri fără observații.</p>" + html;
    out.innerHTML = html;
  } catch (e) { fail(out, e); }
}

async function makeMd() {
  const ta = $("#md");
  show("deck"); ta.value = "Lucrez…";
  try {
    const slides = await raduuReadSlides(false);
    ta.value = "# " + deckName() + "\n\n" + slides.map(raduuSlideToMarkdown).join("\n\n") + "\n";
  } catch (e) { ta.value = "Eroare: " + (e.message || e); }
}

async function makePdf() {
  const out = $("#pdf-out");
  show("deck");
  try {
    const r = await RaduuPdf.exportSelected((m) => busy(out, m));
    const name = dateTag() + " - " + deckName() + " - slide " + r.slides.join(",") + ".pdf";
    const url = URL.createObjectURL(r.blob);
    out.innerHTML = '<div class="card ok">PDF gata: slide-urile ' + esc(r.slides.join(", ")) + "</div>" +
      '<div class="row"><button class="btn primary" id="pdf-dl">Salvează</button><button class="btn" id="pdf-open">Deschide</button></div>';
    $("#pdf-dl").onclick = () => download(r.blob, name);
    $("#pdf-open").onclick = () => window.open(url, "_blank", "noopener");
    download(r.blob, name);
  } catch (e) { fail(out, e); }
}

async function cleanScan() {
  const out = $("#clean-out");
  busy(out);
  try {
    const dirs = await raduuFindWorkBoxes(false), all = await raduuFindWorkBoxes(true);
    const spaces = all.length - dirs.length;
    if (!all.length) { out.innerHTML = '<div class="card ok">Nicio casetă de lucru în deck.</div>'; return; }
    out.innerHTML = '<div class="card">' + dirs.length + " direcții de scriere, " + spaces + " spații think-cell.</div>" +
      '<label class="inline"><input id="clean-spaces" type="checkbox"> și spațiile think-cell (doar dacă graficele sunt puse)</label>' +
      '<button class="btn danger" id="clean-go">Șterge-le definitiv</button>';
    $("#clean-go").onclick = async () => {
      try { const n = await raduuDeleteShapes($("#clean-spaces").checked ? all : dirs); out.innerHTML = '<div class="card ok">Șterse: ' + n + ". Anulezi cu ⌘Z.</div>"; }
      catch (e) { fail(out, e); }
    };
  } catch (e) { fail(out, e); }
}

/* ---------- colours ---------- */

const Colors = {
  proposal: null, history: [],
  sw(el, colors) { el.innerHTML = colors.map((c) => '<span style="background:' + (/^#[0-9A-F]{6}$/i.test(c) ? c : "#fff") + '" title="' + esc(c) + '"></span>').join(""); },
  async refresh() {
    try { const cur = await RaduuPalette.current(); Colors.sw($("#pal-current"), cur || RaduuPalette.TEMPLATE.colors); if (!cur) $("#pal-msg").textContent = "PowerPoint-ul tău nu raportează încă culorile temei (PowerPointApi 1.10)."; }
    catch (e) { $("#pal-msg").textContent = e.message; }
    if (!Colors.proposal) Colors.next();
  },
  next() {
    const lock = $("#pal-lock").checked ? (RaduuPalette.TEMPLATE.colors[0]) : null;
    Colors.proposal = RaduuPalette.generate({ scheme: $("#pal-scheme").value || null, lockAccent: lock });
    Colors.sw($("#pal-new"), Colors.proposal.colors);
    $("#pal-codes").textContent = Colors.proposal.scheme + ": " + Colors.proposal.colors.join("  ");
  },
  async apply(scope, pal) {
    pal = pal || Colors.proposal;
    try {
      const n = await RaduuPalette.apply(pal.colors, scope);
      $("#pal-msg").textContent = "Aplicat pe " + n + " slide-uri. Anulezi cu ⌘Z.";
      Colors.history = [pal].concat(Colors.history.filter((h) => h !== pal)).slice(0, 8);
      $("#pal-history").innerHTML = Colors.history.map((h, i) => '<div class="swatches" data-i="' + i + '">' + h.colors.map((c) => '<span style="background:' + c + '"></span>').join("") + "</div>").join("");
      $("#pal-history").querySelectorAll(".swatches").forEach((el) => el.onclick = () => Colors.apply("all", Colors.history[+el.dataset.i]));
      Colors.refresh();
    } catch (e) { $("#pal-msg").textContent = e.message; }
  }
};

/* ---------- gallery ---------- */

function buildGallery() {
  $("#gallery").innerHTML = Object.keys(RADUU_SLIDES).map((k) =>
    '<button data-k="' + k + '"><img alt="" src="../assets/thumbs/' + k + '.png" />' + esc(RADUU_SLIDES[k]) + "</button>").join("");
  $("#gallery").querySelectorAll("button").forEach((b) => b.onclick = async () => {
    b.style.opacity = ".5";
    try { await raduuInsertSlide(b.dataset.k); } catch (e) { alertInline(e); }
    b.style.opacity = "1";
  });
}
function alertInline(e) { const p = document.createElement("p"); p.className = "err"; p.textContent = e.message || e; $("#gallery").prepend(p); setTimeout(() => p.remove(), 6000); }

/* ---------- settings ---------- */

const GEO = [["L", "Margine stânga"], ["RR", "Margine dreapta"], ["CH_R", "Grafic dreapta"], ["TX_L", "Text stânga"],
  ["T", "Conținut sus"], ["B", "Conținut jos"], ["MID", "Centru"], ["GAP", "Spațiu între blocuri"],
  ["footY", "Sursa (sus)"], ["accent", "Roșu accent"], ["fonts", "Fonturi permise"]];

function loadSettings() {
  const c = raduuConfig();
  $("#s-model").value = c.model;
  $("#s-fmt").value = c.formatting;
  $("#s-geo").innerHTML = GEO.map(([k, l]) => '<div><label for="g-' + k + '">' + esc(l) + '</label><input type="text" id="g-' + k + '" value="' + esc(c[k]) + '"></div>').join("");
}
function saveSettings() {
  const c = raduuConfig();
  c.model = $("#s-model").value;
  c.formatting = $("#s-fmt").value;
  GEO.forEach(([k]) => {
    const v = $("#g-" + k).value.trim();
    if (typeof RADUU_DEFAULTS[k] === "number") c[k] = parseFloat(v.replace(",", ".")) || RADUU_DEFAULTS[k];
    else if (k === "accent") c[k] = /^#[0-9A-F]{6}$/i.test(v) ? v.toUpperCase() : RADUU_DEFAULTS.accent;
    else c[k] = v.slice(0, 200);
  });
  $("#s-msg").textContent = raduuSaveConfig(c) ? "Salvat." : "Nu am putut salva.";
}

/* ---------- wiring ---------- */

Office.onReady(() => {
  RaduuVault.purgeLegacy();
  document.querySelectorAll("nav button").forEach((b) => b.onclick = () => show(b.dataset.v));
  document.querySelectorAll("[data-ai]").forEach((b) => b.onclick = () => runAI(b.dataset.ai));
  $("#lock").onclick = () => { if (RaduuVault.unlocked()) RaduuVault.lock(); lockLabel(); renderVault(); if (!RaduuVault.hasKey()) show("settings"); };

  $("#zk-import").onclick = () => $("#zk-files").click();
  $("#zk-files").onchange = async (ev) => {
    const st = $("#zk-status");
    try { const n = await RaduuZK.importFiles(ev.target.files, (i, t) => { st.textContent = "Citesc " + i + " / " + t + "…"; }); st.textContent = n + " notițe importate."; Zk.status(); }
    catch (e) { st.textContent = e.message; }
    ev.target.value = "";
  };
  $("#zk-wipe").onclick = async () => { await RaduuZK.wipe(); Zk.status(); $("#zk-results").innerHTML = ""; $("#zk-out").innerHTML = ""; };
  $("#zk-search").onclick = Zk.search;

  $("#check-slide").onclick = () => runCheck(false);
  $("#check-deck").onclick = () => runCheck(true);
  $("#pdf-make").onclick = makePdf;
  $("#viz-renum").onclick = async () => { try { const n = await raduuRenumberViz(); $("#clean-out").innerHTML = '<div class="card ok">' + n + " spații renumerotate.</div>"; } catch (e) { fail($("#clean-out"), e); } };
  $("#comma").onclick = async () => { try { const ch = await raduuCommaDecimals(); $("#clean-out").innerHTML = '<div class="card ok">' + (ch ? "Gata." : "Nimic de schimbat.") + "</div>"; } catch (e) { fail($("#clean-out"), e); } };
  $("#clean-scan").onclick = cleanScan;
  $("#md-make").onclick = makeMd;
  $("#md-copy").onclick = () => copyText($("#md").value);
  $("#md-save").onclick = () => download(new Blob([$("#md").value], { type: "text/markdown" }), deckName() + ".md");

  RaduuPalette.SCHEME_NAMES.forEach((s) => { const o = document.createElement("option"); o.value = s; o.textContent = s; $("#pal-scheme").appendChild(o); });
  $("#pal-next").onclick = Colors.next;
  $("#pal-new").onclick = Colors.next;
  $("#pal-scheme").onchange = Colors.next;
  $("#pal-lock").onchange = Colors.next;
  $("#pal-apply-all").onclick = () => Colors.apply("all");
  $("#pal-apply-sel").onclick = () => Colors.apply("selected");
  $("#pal-reset").onclick = () => Colors.apply("all", RaduuPalette.TEMPLATE);
  $("#pal-copy").onclick = () => copyText(Colors.proposal ? Colors.proposal.colors.join(" ") : "");

  buildGallery();
  $("#s-save").onclick = saveSettings;
  $("#s-reset").onclick = () => { raduuSaveConfig({}); loadSettings(); $("#s-msg").textContent = "Valorile din ppr_template.pptx au revenit."; };
  loadSettings(); renderVault(); lockLabel();

  const params = new URLSearchParams(location.search);
  const allowedViews = ["claude", "zk", "deck", "colors", "gallery", "settings"];
  const view = allowedViews.indexOf(params.get("view")) >= 0 ? params.get("view") : "claude";
  show(view);
  const run = params.get("run");
  if (run === "check") runCheck(false);
  else if (run === "md") makeMd();
  else if (run === "pdf") makePdf();
  else if (run === "zk") Zk.search();
  else if (run && AI[run]) runAI(run);
});
