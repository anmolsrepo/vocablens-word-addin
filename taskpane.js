const $ = (id) => document.getElementById(id);

function say(text, ok) {
  $("msg").textContent = text;
  $("msg").className = "small " + (ok ? "ok" : "bad");
}

async function refresh() {
  const { version, error } = await VL.ping();
  $("dot").className = "dot " + (version ? "ok" : "bad");
  $("status").textContent = version ? `Connected to the VocabLens app (v${version})` : "Can't reach the VocabLens app. Is it running?";
  $("detail").hidden = !!version;
  $("detail").textContent = version ? "" : `Details: ${error}`;
}

async function send(sel) {
  const res = await VL.lookup(sel);
  if (res.ok) say(`Sent “${sel.word}” to VocabLens.`, true);
  else say(res.status === 0 ? "The VocabLens app isn't running. Start it and try again." : `Error: ${res.data.error || res.status}`, false);
  refresh();
}

Office.onReady(() => {
  refresh();
  setInterval(refresh, 10000);
  $("selection").onclick = async () => {
    try {
      await send(await VL.readSelection());
    } catch (e) {
      say(e.message === "empty" ? "Select a word in the document first." : e.message === "long" ? "Select a single word or a short phrase." : String(e.message || e), false);
    }
  };
  $("form").onsubmit = (e) => {
    e.preventDefault();
    const word = VL.cleanWord($("word").value);
    if (word) send({ word, context: null });
  };
});

// Connection test: which routes from Word's web view to the app work on this computer.
async function tryFetch(base) {
  const ctrl = new AbortController();
  const t = setTimeout(() => ctrl.abort(), 2500);
  try {
    const r = await fetch(base + "/ping", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}", signal: ctrl.signal });
    return `HTTP ${r.status} ${await r.text()}`;
  } catch (e) {
    return `failed: ${e && e.message ? e.message : e}`;
  } finally {
    clearTimeout(t);
  }
}

async function runDiag() {
  const out = $("diagOut");
  const lines = [];
  const log = (k, v) => { lines.push(`${k}: ${v}`); out.textContent = lines.join("\n"); };
  log("page", location.origin + " secure=" + window.isSecureContext);
  log("ua", navigator.userAgent);
  log("host", `${Office.context.diagnostics.platform} ${Office.context.diagnostics.version}`);
  log("fetch 127.0.0.1", await tryFetch("http://127.0.0.1:47811"));
  log("fetch localhost", await tryFetch("http://localhost:47811"));
  log("fetch [::1]", await tryFetch("http://[::1]:47811"));
  const obw = Office.context.requirements.isSetSupported("OpenBrowserWindowApi", "1.1");
  log("openBrowserWindow supported", obw);
  if (obw) {
    try {
      Office.context.ui.openBrowserWindow("vocablens://lookup?word=serendipity");
      log("openBrowserWindow vocablens://", "called (did the serendipity card open?)");
    } catch (e) {
      log("openBrowserWindow vocablens://", "threw " + (e && e.message ? e.message : e));
    }
  }
}

Office.onReady(() => { $("runDiag").onclick = runDiag; });
