/* ZK: talking points for a slide from Radu's own Bear Zettelkasten.
   - Notes come from a Bear Markdown export that Radu picks from his disk; they are kept in this add-in's
     local IndexedDB on his Mac, never uploaded to GitHub or anywhere else.
   - Search runs locally (BM25 over titles, Key ideas, My take, quotes).
   - Only the notes Radu ticks are sent, with the slide text, to the Claude API to draft talking points. */

const RaduuZK = (() => {
  const DB = "raduu-zk", STORE = "notes", META = "meta";
  let notes = [], index = null;

  const STOP = new Set(("și sau dar din din cu la de pe în un o ce care este sunt fost a al ai ale lui lor mai nu se să ca prin pentru " +
    "despre între până după fără sub peste asupra acest aceasta aceste acești cel cea cei cele dacă cum când unde the and for with that this " +
    "from are was were has have had not but its into over than then they them their there what which who will would can could should about").split(" "));

  function open() {
    return new Promise((resolve, reject) => {
      const r = indexedDB.open(DB, 1);
      r.onupgradeneeded = () => { r.result.createObjectStore(STORE, { keyPath: "id" }); r.result.createObjectStore(META); };
      r.onsuccess = () => resolve(r.result);
      r.onerror = () => reject(r.error);
    });
  }
  function tx(db, stores, mode) { return db.transaction(stores, mode); }
  const done = (t) => new Promise((res, rej) => { t.oncomplete = res; t.onerror = () => rej(t.error); t.onabort = () => rej(t.error); });

  function fold(s) { return s.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase(); }
  function tokens(s) { return fold(s).split(/[^a-z0-9]+/).filter((w) => w.length > 2 && !STOP.has(w)); }

  function clean(md) {
    return md.replace(/!\[[^\]]*\]\([^)]*\)/g, "")
      .replace(/\[([^\]]+)\]\([^)]*\)/g, "$1")
      .replace(/\[\[([^\]|]+)(\|[^\]]*)?\]\]/g, "$1")
      .replace(/<[^>]+>/g, "")
      .replace(/\r/g, "");
  }

  function section(md, names) {
    const re = new RegExp("^#{2,3}\\s*(" + names + ")\\s*$", "im");
    const m = md.match(re);
    if (!m) return "";
    const rest = md.slice(m.index + m[0].length);
    const end = rest.search(/^#{1,3}\s/m);
    return (end < 0 ? rest : rest.slice(0, end)).trim();
  }

  function parse(name, md) {
    md = clean(md);
    const tm = md.match(/^#\s+(.+)$/m);
    const title = (tm ? tm[1] : name.replace(/\.(md|markdown|txt)$/i, "")).trim();
    const tags = Array.from(new Set((md.match(/(^|\s)#[\p{L}0-9_\-/]+/gu) || []).map((t) => t.trim()))).slice(0, 12);
    const key = section(md, "Key ideas|Idei cheie");
    const take = section(md, "My take|Take-ul meu|Părerea mea");
    const quotes = section(md, "Quotes|Citate|Highlights");
    const body = md.replace(/^#\s+.+$/m, "").replace(/(^|\s)#[\p{L}0-9_\-/]+/gu, " ").trim();
    return {
      id: fold(title).slice(0, 200) + "|" + body.length,
      title: title, tags: tags,
      take: take.slice(0, 1500), key: key.slice(0, 1500), quotes: quotes.slice(0, 1500),
      text: body.slice(0, 4000)
    };
  }

  function build() {
    const df = new Map(), docs = [];
    let total = 0;
    notes.forEach((n) => {
      const tf = new Map();
      const add = (w, k) => tf.set(w, (tf.get(w) || 0) + k);
      tokens(n.title).forEach((w) => add(w, 3));
      tokens(n.take + " " + n.key).forEach((w) => add(w, 2));
      tokens(n.text).forEach((w) => add(w, 1));
      let len = 0; tf.forEach((v) => { len += v; });
      total += len;
      tf.forEach((v, w) => df.set(w, (df.get(w) || 0) + 1));
      docs.push({ tf: tf, len: len });
    });
    index = { df: df, docs: docs, avg: total / Math.max(1, docs.length) };
  }

  async function load() {
    const db = await open();
    const t = tx(db, [STORE], "readonly");
    const req = t.objectStore(STORE).getAll();
    notes = await new Promise((res, rej) => { req.onsuccess = () => res(req.result || []); req.onerror = () => rej(req.error); });
    db.close();
    build();
    return notes.length;
  }

  async function meta() {
    const db = await open();
    const req = tx(db, [META], "readonly").objectStore(META).get("info");
    const v = await new Promise((res) => { req.onsuccess = () => res(req.result || null); req.onerror = () => res(null); });
    db.close();
    return v;
  }

  /* files: FileList from <input type=file multiple webkitdirectory> */
  async function importFiles(files, onProgress) {
    const list = Array.from(files).filter((f) => /\.(md|markdown|txt)$/i.test(f.name) && f.size < 2000000);
    if (!list.length) throw new Error("Nu am găsit fișiere .md. În Bear: selectează notițele → File → Export Notes → Markdown, apoi alege dosarul exportat.");
    const parsed = [];
    for (let i = 0; i < list.length; i++) {
      parsed.push(parse(list[i].name, await list[i].text()));
      if (onProgress && i % 200 === 0) onProgress(i, list.length);
    }
    const db = await open();
    const t = tx(db, [STORE, META], "readwrite");
    t.objectStore(STORE).clear();
    parsed.forEach((n) => t.objectStore(STORE).put(n));
    t.objectStore(META).put({ count: parsed.length, date: new Date().toISOString() }, "info");
    await done(t);
    db.close();
    notes = parsed;
    build();
    return parsed.length;
  }

  async function wipe() {
    await new Promise((res) => { const r = indexedDB.deleteDatabase(DB); r.onsuccess = r.onerror = r.onblocked = () => res(); });
    notes = []; index = null;
  }

  function search(query, k) {
    if (!index || !notes.length) return [];
    const q = Array.from(new Set(tokens(query)));
    const N = notes.length, k1 = 1.2, b = 0.75;
    const scored = [];
    index.docs.forEach((d, i) => {
      let s = 0;
      q.forEach((w) => {
        const f = d.tf.get(w);
        if (!f) return;
        const n = index.df.get(w);
        const idf = Math.log(1 + (N - n + 0.5) / (n + 0.5));
        s += idf * (f * (k1 + 1)) / (f + k1 * (1 - b + b * d.len / index.avg));
      });
      if (s > 0) scored.push([s, i]);
    });
    return scored.sort((a, b2) => b2[0] - a[0]).slice(0, k || 8).map(([s, i]) => Object.assign({ score: s }, notes[i]));
  }

  function excerpt(n) {
    return "### " + n.title + "\n" +
      (n.take ? "My take: " + n.take + "\n" : "") +
      (n.key ? "Key ideas: " + n.key + "\n" : "") +
      (n.quotes ? "Quotes: " + n.quotes.slice(0, 900) + "\n" : "") +
      (!n.take && !n.key ? n.text.slice(0, 1200) + "\n" : "");
  }

  async function talkingPoints(slideBrief, picked) {
    const sys = RADUU_STYLE + "\nYou now prepare SPEAKER NOTES: talking points Radu says out loud while this slide is on screen. " +
      "Use only the slide content and the Zettelkasten notes given (Radu's own notes; his 'My take' is his position, prefer it). " +
      "Each point: one or two spoken sentences, natural, in the slide's language, connecting the slide's figures to an idea from a note; " +
      "end each point with the note title in square brackets. Never invent figures, quotes or causes.";
    const user = slideBrief + "\n\nZettelkasten notes:\n" + picked.map(excerpt).join("\n") +
      '\n\nTask: 4-6 talking points. JSON: {"points":[{"text":"...","notes":["note title"]}],"bridge":"one sentence linking to the next slide, or empty"}';
    return raduuParseJSON(await raduuAskClaude(sys, user, 1800));
  }

  return { load, meta, importFiles, wipe, search, talkingPoints, count: () => notes.length };
})();
