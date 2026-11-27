/* PDF of the selected slides: PowerPoint renders the whole deck to PDF (Office.FileType.Pdf), then pdf-lib
   (vendored, pinned, checked with SRI) keeps only the selected pages. Everything happens on this Mac. */

const RaduuPdf = (() => {
  function getFile(type) {
    return new Promise((resolve, reject) => {
      Office.context.document.getFileAsync(type, { sliceSize: 4194304 }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(res.error && res.error.message || "PowerPoint nu a putut genera PDF-ul."));
        const file = res.value, parts = [];
        let i = 0;
        const next = () => file.getSliceAsync(i, (sr) => {
          if (sr.status !== Office.AsyncResultStatus.Succeeded) { file.closeAsync(); return reject(new Error("Nu am putut citi PDF-ul.")); }
          parts.push(new Uint8Array(sr.value.data));
          i++;
          if (i < file.sliceCount) next(); else { file.closeAsync(); resolve(parts); }
        });
        next();
      });
    });
  }

  async function selectedIndexes() {
    return PowerPoint.run(async (ctx) => {
      const all = ctx.presentation.slides, sel = ctx.presentation.getSelectedSlides();
      all.load("items/id"); sel.load("items/id");
      await ctx.sync();
      const order = all.items.map((s) => s.id);
      const idx = sel.items.map((s) => order.indexOf(s.id)).filter((i) => i >= 0).sort((a, b) => a - b);
      return { idx: idx, total: order.length };
    });
  }

  async function exportSelected(onStatus) {
    const say = onStatus || (() => {});
    const { idx, total } = await selectedIndexes();
    if (!idx.length) throw new Error("Selectează slide-urile în panoul din stânga (⌘-click pentru mai multe).");
    say("PowerPoint generează PDF-ul deck-ului…");
    const parts = await getFile(Office.FileType.Pdf);
    const bytes = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
    let o = 0; parts.forEach((p) => { bytes.set(p, o); o += p.length; });
    say("Păstrez slide-urile selectate…");
    const src = await PDFLib.PDFDocument.load(bytes);
    if (src.getPageCount() !== total)
      throw new Error("PDF-ul are " + src.getPageCount() + " pagini, deck-ul " + total + " slide-uri (probabil slide-uri ascunse). Arată-le temporar și încearcă din nou.");
    const out = await PDFLib.PDFDocument.create();
    const pages = await out.copyPages(src, idx);
    pages.forEach((p) => out.addPage(p));
    out.setProducer("Raduu"); out.setCreator("Raduu PowerPoint add-in");
    const data = await out.save();
    return { blob: new Blob([data], { type: "application/pdf" }), slides: idx.map((i) => i + 1) };
  }

  return { exportSelected };
})();
