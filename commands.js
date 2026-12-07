// "Look up in VocabLens" (right-click menu and Home tab): send the selected word to the app.
//
// Nothing selected, or too much: the app's own card says so (same as its keyboard shortcut),
// so Word is free again at once. Only when the app can't be reached does a small dialog
// explain why. Word ends the command when event.completed() is called, which also closes
// the dialog, so that waits for the dialog, but never more than DIALOG_MS: on Word for Mac
// the dialog can open invisibly, and Word ignores the add-in until the command ends.

const VERSION = "0.1.4";
const DIALOG_MS = 8000;

async function lookUp(event) {
  let kind, sel, detail;
  VL.trace("command start");
  try {
    sel = await VL.readSelection();
    VL.trace(`selection "${sel.word}"`);
  } catch (e) {
    if (e.message === "empty" || e.message === "long") {
      sel = { word: "", notice: e.message === "empty" ? "no-selection" : "too-long" };
      VL.trace(`notice ${sel.notice}`);
    } else {
      detail = String((e && (e.debugInfo ? JSON.stringify(e.debugInfo) : e.message)) || e);
      VL.trace(`error ${e && e.name}: ${detail}`);
      return showMessage("error", null, detail, event);
    }
  }

  const res = await VL.lookup(sel);
  VL.trace(`lookup ${res.status} via ${res.via || "-"} ${res.ok ? "" : JSON.stringify(res.data)}`);
  if (res.ok) {
    event.completed();
    return VL.trace("completed");
  }
  kind = res.status === 0 ? "offline" : "error";
  detail = res.data.error || `HTTP ${res.status}`;
  showMessage(kind, sel.word ? sel : null, detail, event);
}

function showMessage(kind, sel, detail, event) {
  let ended = false;
  let dialog = null;
  const end = (why) => {
    if (ended) return;
    ended = true;
    try {
      if (dialog) dialog.close();
    } catch {
      // already closed
    }
    event.completed();
    VL.trace(`completed after dialog (${why})`);
  };
  setTimeout(() => end("timeout"), DIALOG_MS);

  const params = new URLSearchParams({ kind, detail: detail || "" });
  if (sel) params.set("word", sel.word);
  const url = new URL(`message.html?v=${VERSION}&${params}`, location.href).href;
  // Sizes are percentages of the screen.
  Office.context.ui.displayDialogAsync(url, { height: 30, width: 30 }, (result) => {
    VL.trace(`dialog ${kind}: ${result.status}${result.error ? " " + result.error.code + " " + result.error.message : ""}`);
    if (result.status !== Office.AsyncResultStatus.Succeeded) return end("no dialog");
    dialog = result.value;
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, () => end("ok"));
    dialog.addEventHandler(Office.EventType.DialogEventReceived, () => end("closed"));
  });
}

Office.onReady(() => {});
Office.actions.associate("lookUp", lookUp);
window.lookUp = lookUp; // older Word versions look the function up by global name
