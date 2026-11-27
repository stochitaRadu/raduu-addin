/* Shows the message passed in ?msg= as plain text (textContent, never HTML). */
document.getElementById("msg").textContent = (new URLSearchParams(location.search).get("msg") || "").slice(0, 500);
Office.onReady(() => {
  document.getElementById("ok").onclick = () => { try { Office.context.ui.messageParent("close"); } catch (e) { window.close(); } };
});
