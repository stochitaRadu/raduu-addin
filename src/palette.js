/* Colour themes: generate harmonious accent sets (complementary, split-complementary, triadic, analogous,
   tonal) and apply them as the presentation's theme colours (PowerPointApi 1.10), so ptc.py slides and
   think-cell charts that use theme colours follow automatically. */

const RaduuPalette = (() => {
  const TEMPLATE = { name: "Șablonul Public policy research", scheme: "original",
    colors: ["#ED324F", "#1150A0", "#FFA630", "#F6FBED", "#A02B93", "#1F271B"] };
  const SCHEMES = {
    complementar: [0, 180, 20, 200, 0, 180],
    "complementar despicat": [0, 150, 210, 30, 0, 180],
    triadic: [0, 120, 240, 60, 0, 180],
    analog: [0, 30, -30, 60, 0, 180],
    tonal: [0, 0, 0, 0, 180, 0]
  };
  const SCHEME_NAMES = Object.keys(SCHEMES);

  function hsl2hex(h, s, l) {
    h = ((h % 360) + 360) % 360; s /= 100; l /= 100;
    const k = (n) => (n + h / 30) % 12, a = s * Math.min(l, 1 - l);
    const f = (n) => l - a * Math.max(-1, Math.min(k(n) - 3, Math.min(9 - k(n), 1)));
    return "#" + [f(0), f(8), f(4)].map((x) => Math.round(x * 255).toString(16).padStart(2, "0")).join("").toUpperCase();
  }
  function hex2hsl(hex) {
    const r = parseInt(hex.slice(1, 3), 16) / 255, g = parseInt(hex.slice(3, 5), 16) / 255, b = parseInt(hex.slice(5, 7), 16) / 255;
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2;
    let h = 0, s = 0;
    if (mx !== mn) {
      const d = mx - mn;
      s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
      h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
      h *= 60;
    }
    return [h, s * 100, l * 100];
  }
  function lum(hex) {
    const c = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255).map((v) => (v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4)));
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2];
  }
  const contrastOnWhite = (hex) => 1.05 / (lum(hex) + 0.05);

  /* Darken until the colour reads on white (≥ 3:1 for chart fills and red figures). */
  function readable(h, s, l, min) {
    let hex = hsl2hex(h, s, l);
    while (contrastOnWhite(hex) < min && l > 18) { l -= 2; hex = hsl2hex(h, s, l); }
    return hex;
  }

  function generate(opts) {
    opts = opts || {};
    const scheme = opts.scheme || SCHEME_NAMES[Math.floor(Math.random() * SCHEME_NAMES.length)];
    let base = opts.lockAccent || null;
    let h0, s0, l0;
    if (base) { [h0, s0, l0] = hex2hsl(base); } else { h0 = Math.random() * 360; s0 = 62 + Math.random() * 20; l0 = 44 + Math.random() * 8; }
    const offs = SCHEMES[scheme];
    const tonalL = [l0, l0 - 14, l0 + 14, l0 + 26, l0, l0 - 24];
    const colors = offs.map((o, i) => {
      if (i === 0 && base) return base.toUpperCase();
      const jitter = (Math.random() - 0.5) * 8;
      let s = s0, l = l0;
      if (scheme === "tonal") { l = tonalL[i]; s = i === 4 ? 30 : s0 - i * 4; }
      else if (i === 3) { s = Math.max(20, s0 - 30); l = 86; }          // a pale tint, like the template's accent4
      else if (i === 4) { s = s0 - 10; l = l0 - 12; }                    // a deeper version of the main hue
      else if (i === 5) { s = 18; l = 22; }                              // near-black neutral, like accent6
      const hex = i === 3 ? hsl2hex(h0 + o + jitter, s, l) : readable(h0 + o + jitter, Math.min(90, Math.max(10, s)), Math.min(80, Math.max(15, l)), i === 0 ? 3.5 : 3);
      return hex;
    });
    return { name: scheme + " · " + colors[0], scheme: scheme, colors: colors };
  }

  const THEME_KEYS = ["Accent1", "Accent2", "Accent3", "Accent4", "Accent5", "Accent6"];

  async function current() {
    if (!raduuSupports("1.10")) return null;
    return PowerPoint.run(async (ctx) => {
      const slides = ctx.presentation.getSelectedSlides();
      slides.load("items");
      await ctx.sync();
      const sl = slides.items[0] || ctx.presentation.slides.getItemAt(0);
      const res = THEME_KEYS.map((k) => sl.themeColorScheme.getThemeColor(k));
      await ctx.sync();
      return res.map((r) => ("#" + String(r.value).replace(/^#/, "")).toUpperCase());
    });
  }

  /* scope: "all" or "selected" */
  async function apply(colors, scope) {
    if (!raduuSupports("1.10")) throw new Error("Culorile temei se pot schimba doar din PowerPoint cu PowerPointApi 1.10. Actualizează Office, sau copiază codurile și pune-le în Design → Variante → Culori → Particularizare.");
    return PowerPoint.run(async (ctx) => {
      const coll = scope === "selected" ? ctx.presentation.getSelectedSlides() : ctx.presentation.slides;
      coll.load("items");
      await ctx.sync();
      coll.items.forEach((sl) => THEME_KEYS.forEach((k, i) => sl.themeColorScheme.setThemeColor(k, colors[i])));
      await ctx.sync();
      const cfg = raduuConfig();
      cfg.accent = colors[0];
      raduuSaveConfig(cfg);
      return coll.items.length;
    });
  }

  return { TEMPLATE, SCHEME_NAMES, generate, current, apply, contrastOnWhite };
})();
