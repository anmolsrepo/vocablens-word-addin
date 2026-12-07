// Shared by the right-click/ribbon command (commands.js) and the task pane (taskpane.js).
// Reads the selected word in Word and asks the VocabLens desktop app (on this computer,
// 127.0.0.1 only) to show its card. Needs Microsoft 365 / Office 2021 or later.

const VL = (() => {
  // The app listens on both. Word on Mac (WebKit) only allows the https one, which
  // needs the app's certificate trusted once (VocabLens → Settings → Word add-in).
  // Word on Windows (Edge WebView2) can also use plain http on 127.0.0.1.
  const BRIDGES = ["https://localhost:47812", "http://127.0.0.1:47811"];
  let preferred = 0; // the route that worked last
  const MAX_WORD = 100;
  const MAX_CONTEXT = 400;

  /** Collapse whitespace and drop punctuation around the selection ("word," → "word"). */
  function cleanWord(text) {
    return (text || "")
      .replace(/\s+/g, " ")
      .trim()
      .replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, "");
  }

  /** The sentence of `paragraph` that contains `word`, or null. */
  function sentenceAround(paragraph, word) {
    const text = (paragraph || "").replace(/\s+/g, " ");
    const at = text.indexOf(word);
    if (at < 0) return null;
    const before = text.slice(0, at);
    const after = text.slice(at + word.length);
    const start = Math.max(before.lastIndexOf(". "), before.lastIndexOf("? "), before.lastIndexOf("! ")) + 1;
    const endMatch = after.search(/[.?!](\s|$)/);
    const end = endMatch < 0 ? after.length : endMatch + 1;
    let context = (before.slice(start) + word + after.slice(0, end)).trim();
    if (context.length > MAX_CONTEXT) {
      const i = context.indexOf(word);
      const from = Math.max(0, i - MAX_CONTEXT / 2);
      context = "…" + context.slice(from, from + MAX_CONTEXT).trim() + "…";
    }
    return context === word ? null : context;
  }

  /**
   * The selected word and its sentence: { word, context }.
   * Throws Error("empty") when nothing is selected and Error("long") for more than a short phrase.
   */
  async function readSelection() {
    return Word.run(async (ctx) => {
      const sel = ctx.document.getSelection();
      sel.load("text");
      const paras = sel.paragraphs;
      paras.load("items/text");
      await ctx.sync();
      const word = cleanWord(sel.text);
      if (!word) throw new Error("empty");
      if (word.length > MAX_WORD) throw new Error("long");
      const context = paras.items.length === 1 ? sentenceAround(paras.items[0].text, word) : null;
      return { word, context };
    });
  }

  async function postTo(base, path, body, timeoutMs) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), timeoutMs);
    try {
      const res = await fetch(base + path, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(body || {}),
        signal: ctrl.signal,
      });
      const data = await res.json().catch(() => ({}));
      return { ok: res.ok, status: res.status, data };
    } catch (e) {
      // Network error: the app isn't running, or Word's web view blocked the local call.
      return { ok: false, status: 0, data: { error: String(e && e.message ? e.message : e) } };
    } finally {
      clearTimeout(timer);
    }
  }

  /** POST to the app, trying the route that worked last first, then the other. */
  async function post(path, body, timeoutMs) {
    const order = [preferred, ...BRIDGES.keys()].filter((v, i, a) => a.indexOf(v) === i);
    const errors = [];
    for (const i of order) {
      const res = await postTo(BRIDGES[i], path, body, timeoutMs);
      if (res.status !== 0) {
        preferred = i;
        return { ...res, via: BRIDGES[i] };
      }
      errors.push(`${BRIDGES[i].split(":")[0]}: ${res.data.error}`);
    }
    return { ok: false, status: 0, data: { error: errors.join("; ") } };
  }

  /** Ask the app to show the card. */
  const lookup = (sel) => post("/lookup", sel, 3000);

  /** The app's version if it is running and reachable, else null (plus the error, for the pane). */
  async function ping() {
    const res = await post("/ping", {}, 1500);
    return res.ok
      ? { version: res.data.version || "?", via: res.via }
      : { version: null, error: res.data.error || `HTTP ${res.status}` };
  }

  /** Keep the last 20 command events (the pane's Connection test shows them). */
  function trace(msg) {
    try {
      const log = JSON.parse(localStorage.getItem("vl-trace") || "[]");
      log.push(`${new Date().toLocaleTimeString()} ${msg}`);
      localStorage.setItem("vl-trace", JSON.stringify(log.slice(-20)));
    } catch {
      // storage unavailable: tracing is best-effort
    }
  }
  const traceLog = () => JSON.parse(localStorage.getItem("vl-trace") || "[]");

  return { cleanWord, sentenceAround, readSelection, lookup, ping, trace, traceLog };
})();
