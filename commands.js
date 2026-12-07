// "Look up in VocabLens" (right-click menu and Home tab): send the selected word to the app.
// If that fails, a small dialog says why. Word ends the command when event.completed() is
// called, which would also close the dialog, so we call it only once the dialog is closed.

async function lookUp(event) {
  let kind, sel, detail;
  VL.trace("command start");
  try {
    sel = await VL.readSelection();
    VL.trace(`selection "${sel.word}"`);
    const res = await VL.lookup(sel);
    VL.trace(`lookup ${res.status} via ${res.via || "-"} ${res.ok ? "" : JSON.stringify(res.data)}`);
    if (res.ok) {
      event.completed();
      return VL.trace("completed");
    }
    kind = res.status === 0 ? "offline" : "error";
    detail = res.data.error || `HTTP ${res.status}`;
  } catch (e) {
    kind = e.message === "empty" || e.message === "long" ? e.message : "error";
    detail = String((e && (e.debugInfo ? JSON.stringify(e.debugInfo) : e.message)) || e);
    VL.trace(`error ${e && e.name}: ${detail}`);
  }
  showMessage(kind, sel, detail, () => {
    event.completed();
    VL.trace("completed after dialog");
  });
}

function showMessage(kind, sel, detail, done) {
  const params = new URLSearchParams({ kind, detail: detail || "" });
  if (sel) params.set("word", sel.word);
  const url = new URL(`message.html?v=0.1.2&${params}`, location.href).href;
  Office.context.ui.displayDialogAsync(url, { height: 32, width: 28, displayInIframe: true }, (result) => {
    VL.trace(`dialog ${kind}: ${result.status}${result.error ? " " + result.error.code + " " + result.error.message : ""}`);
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
