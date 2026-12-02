// PPT Template Migrator - "Language → English (US)" tab (version 3.2).
// Any deck, any language (English (India), English (UK), Spanish, Tamil, ...): every piece of text gets the
// language English (United States). Nothing else changes - the Python step copies every part without text
// byte for byte and refuses to save if anything other than a language tag would differ.
(function(){
"use strict";
const $ = (s) => document.querySelector(s);
const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const TYPES = {pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  pptm: "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
  potx: "application/vnd.openxmlformats-officedocument.presentationml.template",
  ppsx: "application/vnd.openxmlformats-officedocument.presentationml.slideshow"};
const typeOf = (name) => TYPES[(name.split(".").pop() || "").toLowerCase()] || TYPES.pptx;
function say(t, kind){ const m = $("#l_msg"); m.textContent = t || ""; m.className = "msg" + (t ? " show " + ({good:"good", bad:"bad"}[kind] || "info") : ""); }

let rows = [], seq = 0, working = false;
const queue = [];

function before(info){
  const b = info.before || {};
  const other = Object.entries(b).filter(([k]) => k !== "English (United States)");
  if (!other.length) return `<span class="muted">English (US) only</span>`;
  return other.slice(0, 4).map(([k, v]) => `${esc(k)} <span class="muted">(${v})</span>`).join(", ") + (other.length > 4 ? ", …" : "");
}
function render(){
  $("#l_wrap").style.display = rows.length ? "" : "none";
  $("#l_rows").innerHTML = rows.map(r => {
    let st;
    if (r.error) st = `<span class="pill err">not changed</span> <span class="small">${esc(r.error)}</span>`;
    else if (!r.info) st = `<span class="pill run">${r.busy ? "working…" : "waiting"}</span>`;
    else st = `<span class="pill ok">English (US) &#10003;</span> <span class="small muted">${r.info.already ? "it already was" : r.info.tags + " language tags set"}</span>`;
    return `<tr><td class="name"><b>${esc(r.name)}</b></td><td class="small">${r.info ? before(r.info) : ""}</td><td>${st}</td>
      <td style="white-space:nowrap">${r.out ? `<button data-ldl="${r.id}">Download</button> <button class="link" data-lrep="${r.id}">Details</button>` : ""}
      <button class="link" data-lrm="${r.id}" aria-label="Remove">&times;</button></td></tr>`;
  }).join("");
  const done = rows.filter(r => r.out).length;
  $("#l_dlall").disabled = done < 1 || working;
  $("#l_summary").textContent = rows.length ? `${done} of ${rows.length} in English (US)` : "";
}
async function work(){
  if (working) return;
  working = true; render();
  try {
    if (!PPTM.isReady()) { say("Waiting for the converter to start…"); await PPTM.whenReady(); say(""); }
    while (queue.length) {
      const r = queue.shift();
      if (!rows.includes(r)) continue;
      r.busy = true; render();
      try {
        const buf = await r.file.arrayBuffer();
        const res = await PPTM.rpc("language", {name: r.name, data: buf}, [buf]);
        r.out = new Uint8Array(res.data); r.info = res.info;
      } catch (e) { r.error = e.message || String(e); }
      r.busy = false; r.file = null; render();
    }
  } catch (e) { say(e.message || String(e), "bad"); }
  working = false; render();
  const done = rows.filter(r => r.out).length;
  if (done && !queue.length) say(`${done} deck(s) in English (US). Click Download next to a deck, or Download all.`, "good");
}
function addFiles(list){
  let added = 0;
  for (const f of Array.from(list)) {
    if (!/\.(pptx|pptm|potx|ppsx)$/i.test(f.name)) { say(f.name + " is not a PowerPoint (.pptx) file - skipped.", "bad"); continue; }
    const r = {id: "l" + (++seq), name: f.name, file: f};
    rows.push(r); queue.push(r); added++;
  }
  render();
  if (added) work();
}
const zone = $("#l_drop"), input = $("#l_files");
zone.addEventListener("click", () => input.click());
zone.addEventListener("keydown", e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); } });
input.addEventListener("change", e => { addFiles(e.target.files); e.target.value = ""; });
zone.addEventListener("dragover", e => { e.preventDefault(); zone.classList.add("over"); });
zone.addEventListener("dragleave", () => zone.classList.remove("over"));
zone.addEventListener("drop", e => { e.preventDefault(); zone.classList.remove("over"); addFiles(e.dataTransfer.files); });
$("#l_rows").addEventListener("click", e => {
  const b = e.target.closest("button"); if (!b) return;
  const {ldl, lrep, lrm} = b.dataset;
  const r = rows.find(x => x.id === (ldl || lrep || lrm)); if (!r) return;
  if (ldl) PPTM.saveFile(r.name, r.out, typeOf(r.name), say);
  if (lrep) PPTM.showText("Language – " + r.name, "- " + r.info.summary +
    (r.info.changed_parts.length ? "\n- Parts with a language change: " + r.info.changed_parts.join(", ") : ""));
  if (lrm && !r.busy) { rows = rows.filter(x => x !== r); render(); }
});
$("#l_clear").addEventListener("click", () => { rows = rows.filter(r => r.busy); queue.length = 0; render(); say(""); });
$("#l_dlall").addEventListener("click", async () => {
  const z = new JSZip(), used = new Set();
  for (const r of rows) if (r.out) {
    let n = r.name, k = 2; while (used.has(n.toLowerCase())) n = r.name.replace(/(\.[^.]+)$/, ` (${k++})$1`);
    used.add(n.toLowerCase()); z.file(n, r.out);
  }
  PPTM.saveFile(PPTM.stampName("english_us_decks", ".zip"), await z.generateAsync({type: "uint8array", compression: "STORE"}), "application/zip", say);
});
render();
})();
