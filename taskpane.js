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
