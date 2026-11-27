/* Task pane: Claude buttons, checks, .md export, settings. */

const $ = (s) => document.querySelector(s);
const esc = (t) => String(t).replace(/[&<>"]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[ch]);

function show(view) {
  document.querySelectorAll("nav button").forEach((b) => b.classList.toggle("on", b.dataset.v === view));
  document.querySelectorAll("main section").forEach((s) => s.classList.toggle("on", s.id === "v-" + view));
}

function busy(el, text) { el.innerHTML = '<p class="muted">' + esc(text || "Lucrez…") + "</p>"; }
function fail(el, e) { el.innerHTML = '<p class="err">' + esc(e && e.message ? e.message : e) + "</p>"; }

async function currentSlide() {
  const s = await raduuReadSlides(true);
  if (!s.length) throw new Error("Selectează mai întâi un slide.");
  return s[0];
}

/* ---------- Claude ---------- */

const AI = {
  async title(out) {
    const sl = await currentSlide();
    if (!sl.titleId) throw new Error("Nu găsesc titlul slide-ului.");
    const r = raduuParseJSON(await raduuAskClaude(RADUU_STYLE,
      raduuSlideBrief(sl) + "\n\nTask: propose 3 alternative titles for this slide in Radu's style, each stating the slide's main finding with its figures. " +
      "Split each title into 'accent' (the red part: a framing phrase ending in ': ' or the subject followed by a space) and 'rest'. " +
      "Keep each title under 30 words. If the slide has no figures yet, say so in 'note' and propose titles with '…' where the figure goes. " +
      'JSON: {"titles":[{"accent":"...","rest":"..."}],"note":"..."}'));
    out.innerHTML = (r.titles || []).map((t, i) =>
      '<div class="opt" data-i="' + i + '"><span class="a">' + esc(t.accent) + "</span>" + esc(t.rest) + "</div>").join("") +
      (r.note ? '<p class="muted">' + esc(r.note) + "</p>" : "");
    out.querySelectorAll(".opt").forEach((el) => el.onclick = async () => {
      const t = r.titles[+el.dataset.i];
      try { await raduuSetTitle(sl.id, sl.titleId, t.accent, t.rest); el.style.borderColor = "#3E9B5B"; }
      catch (e) { fail(out, e); }
    });
  },

  async message(out) {
    const sl = await currentSlide();
    const r = raduuParseJSON(await raduuAskClaude(RADUU_STYLE,
      raduuSlideBrief(sl) + "\n\nTask: does this slide carry exactly one message? State the message the slide actually carries in one sentence, " +
      "list competing messages if any, list concrete items to cut or move to another slide, and say whether the title states that message. " +
      'JSON: {"one_message":true,"message":"...","competing":["..."],"cut":["..."],"title_ok":true,"title_comment":"..."}'));
    out.innerHTML =
      '<div class="card' + (r.one_message ? " ok" : "") + '"><b>' + (r.one_message ? "Un singur mesaj" : "Mai multe mesaje") + "</b><br>" + esc(r.message || "") + "</div>" +
      (r.competing && r.competing.length ? "<b>Mesaje concurente</b><ul>" + r.competing.map((x) => "<li>" + esc(x) + "</li>").join("") + "</ul>" : "") +
      (r.cut && r.cut.length ? "<b>De tăiat sau mutat</b><ul>" + r.cut.map((x) => "<li>" + esc(x) + "</li>").join("") + "</ul>" : "") +
      '<div class="card' + (r.title_ok ? " ok" : "") + '"><b>Titlul</b><br>' + esc(r.title_comment || (r.title_ok ? "Spune mesajul." : "Nu spune mesajul.")) + "</div>";
  },

  async directions(out) {
    const sl = await currentSlide();
    const r = raduuParseJSON(await raduuAskClaude(RADUU_STYLE,
      raduuSlideBrief(sl) + "\n\nTask: give Radu 3-4 writing directions for this slide's commentary: short questions or prompts that point him to " +
      "which figure to use (turning-point year, peak versus now, extremes by name, absolute count next to the share) and where his own policy explanation goes. " +
      "Do NOT write the commentary itself and do not supply causes. Each direction under 20 words. " +
      'JSON: {"directions":["..."]}'));
    const list = (r.directions || []).slice(0, 4);
    out.innerHTML = "<ul>" + list.map((x) => "<li>" + esc(x) + "</li>").join("") + "</ul>" +
      '<button class="btn primary" id="dir-put">Pune-le pe slide</button>';
    $("#dir-put").onclick = async () => {
      try { await raduuInsertDirection("✎ Direcție de scriere\n" + list.map((x) => "• " + x).join("\n")); $("#dir-put").textContent = "Adăugat pe slide"; }
      catch (e) { fail(out, e); }
    };
  }
};

/* ---------- checks ---------- */

async function runCheck(all) {
  const out = $("#check-out");
  busy(out);
  try {
    const c = raduuConfig();
    const slides = await raduuReadSlides(!all);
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

/* ---------- export ---------- */

function deckName() {
  try {
    const u = decodeURIComponent(Office.context.document.url || "");
    const n = u.split(/[\\/]/).pop().replace(/\.pptx?$/i, "");
    if (n) return n;
  } catch (e) { /* unsaved deck */ }
  return "deck";
}

async function makeMd() {
  const ta = $("#md");
  ta.value = "Lucrez…";
  try {
    const slides = await raduuReadSlides(false);
    ta.value = "# " + deckName() + "\n\n_Feedbackul se scrie în italic, sub slide-ul la care se referă._\n\n" +
      slides.map(raduuSlideToMarkdown).join("\n\n") + "\n";
  } catch (e) { ta.value = "Eroare: " + (e.message || e); }
}

/* ---------- settings ---------- */

const GEO = [["L", "Margine stânga"], ["RR", "Margine dreapta"], ["CH_R", "Grafic dreapta"], ["TX_L", "Text stânga"],
  ["T", "Conținut sus"], ["B", "Conținut jos"], ["MID", "Centru"], ["GAP", "Spațiu între blocuri"],
  ["footY", "Sursa (sus)"], ["accent", "Roșu accent"], ["fonts", "Fonturi permise"]];

function loadSettings() {
  const c = raduuConfig();
  $("#s-key").value = c.apiKey || "";
  $("#s-model").value = c.model;
  $("#s-fmt").value = c.formatting;
  $("#s-geo").innerHTML = GEO.map(([k, l]) => '<div><label for="g-' + k + '">' + esc(l) + '</label><input id="g-' + k + '" value="' + esc(c[k]) + '"></div>').join("");
}

function saveSettings() {
  const c = raduuConfig();
  c.apiKey = $("#s-key").value.trim();
  c.model = $("#s-model").value;
  c.formatting = $("#s-fmt").value;
  GEO.forEach(([k]) => {
    const v = $("#g-" + k).value.trim();
    c[k] = typeof RADUU_DEFAULTS[k] === "number" ? (parseFloat(v.replace(",", ".")) || RADUU_DEFAULTS[k]) : v;
  });
  $("#s-msg").textContent = raduuSaveConfig(c) ? "Salvat." : "Nu am putut salva (stocarea e blocată).";
}

/* ---------- wiring ---------- */

Office.onReady(() => {
  document.querySelectorAll("nav button").forEach((b) => b.onclick = () => show(b.dataset.v));
  document.querySelectorAll("[data-ai]").forEach((b) => b.onclick = async () => {
    const out = $("#ai-out");
    busy(out, "Întreb Claude…");
    try { await AI[b.dataset.ai](out); } catch (e) { fail(out, e); }
  });
  $("#check-slide").onclick = () => runCheck(false);
  $("#check-deck").onclick = () => runCheck(true);
  $("#md-make").onclick = makeMd;
  $("#md-copy").onclick = async () => {
    try { await navigator.clipboard.writeText($("#md").value); } catch (e) { $("#md").select(); document.execCommand("copy"); }
  };
  $("#md-save").onclick = () => {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([$("#md").value], { type: "text/markdown" }));
    a.download = deckName() + ".md";
    a.click();
  };
  $("#s-save").onclick = saveSettings;
  $("#s-reset").onclick = () => {
    const key = raduuConfig().apiKey;
    raduuSaveConfig({ apiKey: key });
    loadSettings();
    $("#s-msg").textContent = "Ghidajele și culorile au revenit la valorile din ppr_template.pptx.";
  };
  loadSettings();

  const params = new URLSearchParams(location.search);
  const view = params.get("view") || "claude";
  show(view);
  if (!raduuConfig().apiKey && view === "claude") show("settings");
  const run = params.get("run");
  if (run === "check") runCheck(false);
  if (run === "md") makeMd();
  if (run && AI[run] && raduuConfig().apiKey) { busy($("#ai-out"), "Întreb Claude…"); AI[run]($("#ai-out")).catch((e) => fail($("#ai-out"), e)); }
});
