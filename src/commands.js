/* Ribbon buttons that act directly (no task pane). Each function name matches a FunctionName in manifest.xml. */

/* Small message window; resolves when it is closed, so the command stays alive until then. */
function raduuNotify(message) {
  return new Promise((resolve) => {
    try {
      const url = raduuBaseUrl() + "dialog.html?msg=" + encodeURIComponent(message);
      Office.context.ui.displayDialogAsync(url, { height: 22, width: 28, displayInIframe: true }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) return resolve();
        const dlg = res.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, () => { dlg.close(); resolve(); });
        dlg.addEventHandler(Office.EventType.DialogEventReceived, () => resolve());
      });
    } catch (e) { resolve(); }
  });
}

function raduuCommand(fn) {
  return async function (event) {
    try {
      const msg = await fn();
      if (typeof msg === "string" && msg) await raduuNotify(msg);
    } catch (e) {
      await raduuNotify(e && e.message ? e.message : String(e));
    }
    event.completed();
  };
}

const RADUU_COMMANDS = {
  spaceFull: () => raduuInsertSpace("full"),
  spaceSide: () => raduuInsertSpace("side"),
  spaceTwo: () => raduuInsertSpace("two"),
  redFigure: () => raduuToggleRed(),
  underline: () => raduuToggleUnderline(),
  markup: async () => { const n = await raduuApplyMarkup(); return n ? "" : "Nu am găsit ==roșu==, __subliniat__ sau **bold** pe slide."; },
  direction: () => raduuInsertDirection(),
  callout: () => raduuInsertCallout("accent"),
  calloutMethod: () => raduuInsertCallout("method"),
  marker: () => raduuInsertMarker(),
  dots: () => raduuInsertDots(),
  source: async () => { await raduuInsertSource(); return ""; }
};
Object.keys(RADUU_SLIDES).forEach((k) => { RADUU_COMMANDS["slide_" + k] = () => raduuInsertSlide(k); });

Office.onReady(() => {
  Object.keys(RADUU_COMMANDS).forEach((name) => {
    const handler = raduuCommand(RADUU_COMMANDS[name]);
    window[name] = handler;                       // older hosts look up globals
    try { Office.actions.associate(name, handler); } catch (e) { /* not available on older hosts */ }
  });
});
