// "Look up in VocabLens" (right-click menu and Home tab): send the selected word to the app.
// If that fails, a small dialog says why. Word ends the command when event.completed() is
// called, which would also close the dialog, so we call it only once the dialog is closed.

async function lookUp(event) {
  let kind, sel, detail;
  try {
    sel = await VL.readSelection();
    const res = await VL.lookup(sel);
    if (res.ok) return event.completed();
    kind = res.status === 0 ? "offline" : "error";
    detail = res.data.error || `HTTP ${res.status}`;
  } catch (e) {
    kind = e.message === "empty" || e.message === "long" ? e.message : "error";
    detail = String(e.message || e);
  }
  showMessage(kind, sel, detail, () => event.completed());
}

function showMessage(kind, sel, detail, done) {
  const params = new URLSearchParams({ kind, detail: detail || "" });
  if (sel) {
    params.set("word", sel.word);
    params.set("link", VL.appLink(sel));
  }
  const url = new URL(`message.html?v=0.1.1&${params}`, location.href).href;
  Office.context.ui.displayDialogAsync(url, { height: 32, width: 28, displayInIframe: true }, (result) => {
    if (result.status !== Office.AsyncResultStatus.Succeeded) return done();
    const dialog = result.value;
    const finish = () => {
      dialog.close();
      done();
    };
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, finish);
    dialog.addEventHandler(Office.EventType.DialogEventReceived, done); // closed with ✕
  });
}

Office.onReady(() => {});
Office.actions.associate("lookUp", lookUp);
window.lookUp = lookUp; // older Word versions look the function up by global name
