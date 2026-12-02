// PPT Template Migrator - "Restore comments" tab (version 3.2).
// Puts the review comments of the OLD decks back into the NEW decks. Only comment parts and their links are
// written; every other part must stay byte-for-byte the same (checked). Then, like every deck this site hands
// out, the deck is set to English (United States) everywhere by the Language step (only language tags change).
// The same logic as the separate PPT Comment Restorer tool.
(function(){
"use strict";
const NS = {
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
  p188: "http://schemas.microsoft.com/office/powerpoint/2018/8/main",
  pc: "http://schemas.microsoft.com/office/powerpoint/2013/main/command",
  ac: "http://schemas.microsoft.com/office/drawing/2013/main/command",
  a16: "http://schemas.microsoft.com/office/drawing/2014/main",
};
const XMLNS = "http://www.w3.org/2000/xmlns/";
const RT_MODERN = "http://schemas.microsoft.com/office/2018/10/relationships/comments";
const RT_AUTHORS = "http://schemas.microsoft.com/office/2018/10/relationships/authors";
const RT_LEGACY = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const RT_LEGACY_AUTH = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors";
const CT_MODERN = "application/vnd.ms-powerpoint.comments+xml";
const CT_AUTHORS = "application/vnd.ms-powerpoint.authors+xml";
const CT_LEGACY = "application/vnd.openxmlformats-officedocument.presentationml.comments+xml";
const CT_LEGACY_AUTH = "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
// the only parts this tool may write: comments, their authors, the links to them, the content-type list
const ALLOWED = [/^\[Content_Types\]\.xml$/, /^ppt\/_rels\/presentation\.xml\.rels$/, /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/,
                 /^ppt\/comments\/[^/]+\.xml$/, /^ppt\/authors[^/]*\.xml$/, /^ppt\/commentAuthors[^/]*\.xml$/];

const $ = (s) => document.querySelector(s);
const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
function say(t, kind){ const m = $("#c_msg"); m.textContent = t || ""; m.className = "msg" + (t ? " show " + ({good:"good", bad:"bad"}[kind] || "info") : ""); }

// ------------------------------------------------------------------ package helpers
function dirname(p){ const i = p.lastIndexOf("/"); return i < 0 ? "" : p.slice(0, i); }
function basename(p){ return p.slice(p.lastIndexOf("/") + 1); }
function resolveTarget(source, target){
  if (target.startsWith("/")) return target.slice(1);
  const parts = dirname(source) ? dirname(source).split("/") : [];
  for (const seg of target.split("/")) { if (seg === "..") parts.pop(); else if (seg && seg !== ".") parts.push(seg); }
  return parts.join("/");
}
function relativeTarget(source, target){
  const from = dirname(source).split("/").filter(Boolean), to = target.split("/");
  let i = 0; while (i < from.length && i < to.length - 1 && from[i] === to[i]) i++;
  return "../".repeat(from.length - i) + to.slice(i).join("/");
}
function relsPath(part){ return (dirname(part) ? dirname(part) + "/" : "") + "_rels/" + basename(part) + ".rels"; }
function kids(el){ return Array.from(el.children); }
function serialize(doc){ return DECL + new XMLSerializer().serializeToString(doc).replace(/^\s*<\?xml[^>]*\?>\s*/, ""); }

class Deck {
  constructor(file, bytes, zip){ this.name = file.name; this.bytes = bytes; this.zip = zip; this.docs = new Map(); this.dirty = new Set(); }
  static async open(file){
    const bytes = await file.arrayBuffer();
    const zip = await JSZip.loadAsync(bytes);
    if (!zip.file("ppt/presentation.xml")) throw new Error("not a PowerPoint (.pptx) file");
    return new Deck(file, bytes, zip);
  }
  has(p){ return !!this.zip.file(p) || this.docs.has(p); }
  async doc(p){
    if (this.docs.has(p)) return this.docs.get(p);
    const f = this.zip.file(p); if (!f) return null;
    const d = new DOMParser().parseFromString(await f.async("string"), "application/xml");
    if (d.getElementsByTagName("parsererror").length) throw new Error("cannot read " + p);
    this.docs.set(p, d); return d;
  }
  put(p, doc){ this.docs.set(p, doc); this.dirty.add(p); }
  async rels(part){
    const d = await this.doc(relsPath(part)); if (!d) return [];
    return kids(d.documentElement).map(el => ({Id: el.getAttribute("Id"), Type: el.getAttribute("Type"),
      Target: el.getAttribute("Target"), Mode: el.getAttribute("TargetMode"), el}));
  }
  async addRel(part, type, target){
    const rp = relsPath(part);
    let d = await this.doc(rp);
    if (!d) d = document.implementation.createDocument(NS.rel, "Relationships", null);
    const ids = new Set(kids(d.documentElement).map(e => e.getAttribute("Id")));
    let n = 1; while (ids.has("rId" + n)) n++;
    const el = d.createElementNS(NS.rel, "Relationship");
    el.setAttribute("Id", "rId" + n); el.setAttribute("Type", type); el.setAttribute("Target", relativeTarget(part, target));
    d.documentElement.appendChild(el);
    this.put(rp, d);
  }
  async override(part, ct){
    const d = await this.doc("[Content_Types].xml");
    for (const o of d.getElementsByTagNameNS(NS.ct, "Override"))
      if ((o.getAttribute("PartName") || "").toLowerCase() === ("/" + part).toLowerCase()) return;
    const o = d.createElementNS(NS.ct, "Override");
    o.setAttribute("PartName", "/" + part); o.setAttribute("ContentType", ct);
    d.documentElement.appendChild(o);
    this.put("[Content_Types].xml", d);
  }
  freeName(pattern){ let n = 1; while (this.has(pattern.replace("#", n))) n++; return pattern.replace("#", n); }
  async presPart(type){
    const r = (await this.rels("ppt/presentation.xml")).find(x => x.Type === type && x.Mode !== "External");
    return r ? resolveTarget("ppt/presentation.xml", r.Target) : null;
  }
  async slides(){
    const pres = "ppt/presentation.xml", pd = await this.doc(pres);
    const byId = new Map((await this.rels(pres)).map(r => [r.Id, r]));
    const out = [];
    let num = 0;
    for (const s of Array.from(pd.getElementsByTagNameNS(NS.p, "sldId"))) {
      num++;
      const r = byId.get(s.getAttributeNS(NS.r, "id")); if (!r) continue;
      const part = resolveTarget(pres, r.Target), sd = await this.doc(part); if (!sd) continue;
      const text = Array.from(sd.getElementsByTagNameNS(NS.a, "t")).map(t => t.textContent).join(" ");
      const cid = sd.getElementsByTagNameNS(NS.p14, "creationId")[0];
      const shapes = new Map();
      for (const c of Array.from(sd.getElementsByTagNameNS(NS.p, "cNvPr"))) {
        const cr = c.getElementsByTagNameNS(NS.a16, "creationId")[0];
        const k = c.getAttribute("id"); if (!shapes.has(k)) shapes.set(k, new Set());
        shapes.get(k).add(cr ? cr.getAttribute("id") : null);
      }
      const sr = await this.rels(part);
      out.push({num, sldId: s.getAttribute("id"), part, text, words: wordset(text),
        creationId: cid ? cid.getAttribute("val") : null, shapes,
        modern: sr.filter(x => x.Type === RT_MODERN && x.Mode !== "External").map(x => resolveTarget(part, x.Target)).filter(p => this.has(p)),
        legacy: sr.filter(x => x.Type === RT_LEGACY && x.Mode !== "External").map(x => resolveTarget(part, x.Target)).filter(p => this.has(p))});
    }
    return out;
  }
}

function wordset(t){ return new Set((t.toLowerCase().match(/[\p{L}\p{N}]+/gu)) || []); }
function sim(a, b){
  if (!a.words.size && !b.words.size) return 1;
  let inter = 0; for (const w of a.words) if (b.words.has(w)) inter++;
  return inter / (a.words.size + b.words.size - inter || 1);
}
function matchSlides(old, neu){
  const map = new Map(), used = new Set();
  for (const o of old) {                                   // same slide (PowerPoint keeps a slide's number in the file)
    const n = neu.find(x => x.sldId === o.sldId && !used.has(x));
    if (n && sim(o, n) >= 0.3) { map.set(o, {n, how: "same slide"}); used.add(n); }
  }
  for (const o of old) {                                   // same text
    if (map.has(o)) continue;
    let best = null, bs = 0;
    for (const n of neu) { if (used.has(n)) continue; const s = sim(o, n); if (s > bs) { bs = s; best = n; } }
    if (best && bs >= 0.6) { map.set(o, {n: best, how: "same text"}); used.add(best); }
  }
  // same position: only when most slides already matched (so the two decks are surely the same lesson)
  if (old.length === neu.length && map.size >= 0.6 * old.length) for (const o of old) {
    if (map.has(o)) continue;
    const n = neu[o.num - 1];
    if (n && !used.has(n)) { map.set(o, {n, how: "same position"}); used.add(n); }
  }
  return map;
}

// ------------------------------------------------------------------ comments
function modernItems(doc){ return kids(doc.documentElement).filter(e => e.namespaceURI === NS.p188 && e.localName === "cm"); }
function legacyItems(doc){ return kids(doc.documentElement).filter(e => e.namespaceURI === NS.p && e.localName === "cm"); }
function legacyText(cm){ const t = cm.getElementsByTagNameNS(NS.p, "text")[0]; return t ? t.textContent : ""; }

async function inventory(deck, slides){
  // every comment in the deck: modern ids, legacy keys, counts per slide
  const ids = new Set(), keys = new Set(), per = new Map();
  const authPart = await deck.presPart(RT_LEGACY_AUTH);
  const names = new Map();
  if (authPart) { const ad = await deck.doc(authPart); if (ad) for (const a of Array.from(ad.getElementsByTagNameNS(NS.p, "cmAuthor"))) names.set(a.getAttribute("id"), a.getAttribute("name") || ""); }
  for (const s of slides) {
    let c = 0;
    for (const p of s.modern) { const d = await deck.doc(p); for (const cm of modernItems(d)) { ids.add(cm.getAttribute("id")); c++; } }
    for (const p of s.legacy) { const d = await deck.doc(p); for (const cm of legacyItems(d)) {
      keys.add((names.get(cm.getAttribute("authorId")) || "") + "|" + cm.getAttribute("dt") + "|" + legacyText(cm)); c++; } }
    per.set(s, c);
  }
  return {ids, keys, per, names};
}

function newModernDoc(){
  const d = document.implementation.createDocument(NS.p188, "p188:cmLst", null);
  const r = d.documentElement;
  r.setAttributeNS(XMLNS, "xmlns:a", NS.a); r.setAttributeNS(XMLNS, "xmlns:r", NS.r); r.setAttributeNS(XMLNS, "xmlns:p188", NS.p188);
  return d;
}
function newAuthorsDoc(){
  const d = document.implementation.createDocument(NS.p188, "p188:authorLst", null);
  const r = d.documentElement;
  r.setAttributeNS(XMLNS, "xmlns:a", NS.a); r.setAttributeNS(XMLNS, "xmlns:r", NS.r); r.setAttributeNS(XMLNS, "xmlns:p188", NS.p188);
  return d;
}
function newLegacyDoc(root){
  const d = document.implementation.createDocument(NS.p, "p:" + root, null);
  const r = d.documentElement;
  r.setAttributeNS(XMLNS, "xmlns:a", NS.a); r.setAttributeNS(XMLNS, "xmlns:r", NS.r); r.setAttributeNS(XMLNS, "xmlns:p", NS.p);
  return d;
}
const hex = (v) => (Number(v) >>> 0).toString(16).toUpperCase();

function fixAnchors(cm, n){
  // the comment's slide is the new slide; a box it was fixed to must be on the new slide, else the slide itself
  let moved = false;
  for (const lst of kids(cm)) {
    if (!lst.localName.endsWith("MkLst")) continue;
    for (const sm of Array.from(lst.getElementsByTagNameNS(NS.pc, "sldMk"))) {
      sm.setAttribute("sldId", n.sldId);
      if (n.creationId) sm.setAttribute("cId", n.creationId);
    }
    if (lst.namespaceURI !== NS.ac) continue;
    const marks = kids(lst).filter(m => m.namespaceURI === NS.ac && m.hasAttribute("id"));
    const ok = marks.every(m => n.shapes.has(m.getAttribute("id")) &&
      (!m.hasAttribute("creationId") || n.shapes.get(m.getAttribute("id")).has(m.getAttribute("creationId"))));
    if (ok) continue;
    const doc = cm.ownerDocument, sl = doc.createElementNS(NS.pc, "pc:sldMkLst");
    for (const m of kids(lst)) if (m.namespaceURI === NS.pc) sl.appendChild(m);
    if (!sl.children.length) continue;
    cm.replaceChild(sl, lst);
    moved = true;
  }
  return moved;
}

async function restore(oldD, newD, opts){
  const rep = {rows: [], lost: [], added: 0, already: 0, moved: 0, oldTotal: 0};
  const oldS = await oldD.slides(), newS = await newD.slides();
  const oldInv = await inventory(oldD, oldS), newInv = await inventory(newD, newS);
  const map = matchSlides(oldS, newS);
  rep.matched = map.size; rep.slides = oldS.length;
  if (oldS.length && map.size < 0.4 * oldS.length) {
    rep.notSame = true;                        // e.g. the wrong old deck was paired: put nothing anywhere
    for (const o of oldS) { const had = oldInv.per.get(o) || 0; if (had) { rep.oldTotal += had; rep.lost.push({o, had}); } }
    return rep;
  }
  // authors
  const oldAuthP = await oldD.presPart(RT_AUTHORS), oldAuth = new Map();
  if (oldAuthP) { const d = await oldD.doc(oldAuthP); if (d) for (const a of kids(d.documentElement)) if (a.localName === "author") oldAuth.set(a.getAttribute("id"), a); }
  let newAuthP = await newD.presPart(RT_AUTHORS), newAuthDoc = newAuthP ? await newD.doc(newAuthP) : null;
  const ensureAuthor = async (id) => {
    if (!oldAuth.has(id)) return;
    if (!newAuthDoc) {
      newAuthP = newD.has("ppt/authors.xml") ? newD.freeName("ppt/authors#.xml") : "ppt/authors.xml";
      newAuthDoc = newAuthorsDoc();
      await newD.addRel("ppt/presentation.xml", RT_AUTHORS, newAuthP);
      await newD.override(newAuthP, CT_AUTHORS);
    }
    if (kids(newAuthDoc.documentElement).some(a => a.getAttribute("id") === id)) return;
    newAuthDoc.documentElement.appendChild(newAuthDoc.importNode(oldAuth.get(id), true));
    newD.put(newAuthP, newAuthDoc);
  };
  // legacy authors
  const oldLAP = await oldD.presPart(RT_LEGACY_AUTH);
  const oldLA = new Map();
  if (oldLAP) { const d = await oldD.doc(oldLAP); if (d) for (const a of Array.from(d.getElementsByTagNameNS(NS.p, "cmAuthor"))) oldLA.set(a.getAttribute("id"), a); }
  let newLAP = await newD.presPart(RT_LEGACY_AUTH), newLADoc = newLAP ? await newD.doc(newLAP) : null;
  const legacyAuthor = async (oldId) => {
    const oa = oldLA.get(oldId); const name = oa ? oa.getAttribute("name") : "Unknown", ini = oa ? oa.getAttribute("initials") : "";
    if (!newLADoc) {
      newLAP = "ppt/commentAuthors.xml"; newLADoc = newLegacyDoc("cmAuthorLst");
      await newD.addRel("ppt/presentation.xml", RT_LEGACY_AUTH, newLAP);
      await newD.override(newLAP, CT_LEGACY_AUTH);
    }
    const list = Array.from(newLADoc.getElementsByTagNameNS(NS.p, "cmAuthor"));
    let a = list.find(x => x.getAttribute("name") === name && (x.getAttribute("initials") || "") === (ini || ""));
    if (!a) {
      a = newLADoc.createElementNS(NS.p, "p:cmAuthor");
      const ids = list.map(x => +x.getAttribute("id") || 0), clr = list.map(x => +x.getAttribute("clrIdx") || 0);
      a.setAttribute("id", String(ids.length ? Math.max(...ids) + 1 : 0)); a.setAttribute("name", name);
      a.setAttribute("initials", ini || ""); a.setAttribute("lastIdx", "0");
      a.setAttribute("clrIdx", String(clr.length ? Math.max(...clr) + 1 : 0));
      newLADoc.documentElement.appendChild(a);
    }
    newD.put(newLAP, newLADoc);
    return a;
  };

  for (const o of oldS) {
    const had = oldInv.per.get(o) || 0;
    if (!had) continue;
    rep.oldTotal += had;
    const m = map.get(o);
    if (!m) { rep.lost.push({o, had}); continue; }
    const n = m.n;
    const row = {o, n, how: m.how, had, newHad: newInv.per.get(n) || 0, added: 0, already: 0, moved: 0};
    // modern comments
    let target = n.modern[0] || null, tdoc = target ? await newD.doc(target) : null;
    for (const p of o.modern) {
      const od = await oldD.doc(p);
      for (const cm of modernItems(od)) {
        if (newInv.ids.has(cm.getAttribute("id"))) { row.already++; continue; }
        if (!tdoc) {
          target = "ppt/comments/modernComment_" + hex(n.sldId) + "_" + hex(n.creationId || 0) + ".xml";
          if (newD.has(target)) target = newD.freeName(target.replace(".xml", "_#.xml"));
          tdoc = newModernDoc();
          await newD.addRel(n.part, RT_MODERN, target);
          await newD.override(target, CT_MODERN);
        }
        const c = tdoc.importNode(cm, true);
        if (fixAnchors(c, n)) row.moved++;
        const authors = new Set([c, ...Array.from(c.getElementsByTagName("*"))].map(e => e.getAttribute("authorId")).filter(Boolean));
        for (const id of authors) await ensureAuthor(id);
        tdoc.documentElement.appendChild(c);
        newInv.ids.add(cm.getAttribute("id"));
        newD.put(target, tdoc);
        row.added++;
      }
    }
    // legacy (older PowerPoint) comments
    let ltarget = n.legacy[0] || null, ldoc = ltarget ? await newD.doc(ltarget) : null;
    for (const p of o.legacy) {
      const od = await oldD.doc(p);
      for (const cm of legacyItems(od)) {
        const oa = oldLA.get(cm.getAttribute("authorId"));
        const key = (oa ? oa.getAttribute("name") : "") + "|" + cm.getAttribute("dt") + "|" + legacyText(cm);
        if (newInv.keys.has(key)) { row.already++; continue; }
        if (!ldoc) {
          ltarget = newD.freeName("ppt/comments/comment#.xml");
          ldoc = newLegacyDoc("cmLst");
          await newD.addRel(n.part, RT_LEGACY, ltarget);
          await newD.override(ltarget, CT_LEGACY);
        }
        const a = await legacyAuthor(cm.getAttribute("authorId"));
        const c = ldoc.importNode(cm, true);
        const idx = (+a.getAttribute("lastIdx") || 0) + 1;
        a.setAttribute("lastIdx", String(idx));
        c.setAttribute("authorId", a.getAttribute("id")); c.setAttribute("idx", String(idx));
        ldoc.documentElement.appendChild(c);
        newInv.keys.add(key);
        newD.put(ltarget, ldoc);
        row.added++;
      }
    }
    rep.added += row.added; rep.already += row.already; rep.moved += row.moved;
    rep.rows.push(row);
  }
  return rep;
}

async function buildAndCheck(newD){
  for (const p of newD.dirty) if (!ALLOWED.some(rx => rx.test(p))) throw new Error("refused to change " + p);
  // links that were in the file stay exactly as they were: only new links are added
  const before = await JSZip.loadAsync(newD.bytes);
  for (const p of newD.dirty) {
    if (!p.endsWith(".rels") || !before.file(p)) continue;
    const old = new DOMParser().parseFromString(await before.file(p).async("string"), "application/xml");
    const now = new Map(kids(newD.docs.get(p).documentElement).map(e => [e.getAttribute("Id"), e]));
    for (const e of kids(old.documentElement)) {
      const x = now.get(e.getAttribute("Id"));
      if (!x || x.getAttribute("Type") !== e.getAttribute("Type") || x.getAttribute("Target") !== e.getAttribute("Target"))
        throw new Error("a link in " + p + " would change");
    }
  }
  for (const p of newD.dirty) newD.zip.file(p, serialize(newD.docs.get(p)), {createFolders: false});
  const out = await newD.zip.generateAsync({type: "uint8array", compression: "DEFLATE", compressionOptions: {level: 6}});
  // every other part must be byte-for-byte what it was
  const after = await JSZip.loadAsync(out);
  let same = 0;
  for (const name of Object.keys(before.files)) {
    const f = before.files[name]; if (f.dir) continue;
    if (newD.dirty.has(name)) continue;
    const g = after.file(name);
    if (!g) throw new Error("part missing after saving: " + name);
    const x = await f.async("uint8array"), y = await g.async("uint8array");
    if (x.length !== y.length) throw new Error("part changed: " + name);
    for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) throw new Error("part changed: " + name);
    same++;
  }
  return {out, same, changed: Array.from(newD.dirty).sort()};
}

// ------------------------------------------------------------------ the tab
const PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
let oldFiles = [], newFiles = [];
let pairs = [];          // {neu: file, old: file|null, info, result}
function stem(name){ return name.replace(/\.pptx$/i, "").replace(/^(NEW_)+/i, "").replace(/\s*\(\d+\)$/, "").toLowerCase(); }
function rebuildPairs(){
  const keep = new Map(pairs.map(p => [p.neu, p]));
  pairs = newFiles.map(nf => {
    const was = keep.get(nf);
    if (was && (was.old === null || oldFiles.includes(was.old))) return was;
    return {neu: nf, old: oldFiles.find(o => stem(o.name) === stem(nf.name)) || null, info: null, result: null};
  });
  // one old and one new deck left without a partner: they belong together
  const freeOld = oldFiles.filter(o => !pairs.some(p => p.old === o)), freeNew = pairs.filter(p => !p.old);
  if (freeOld.length === 1 && freeNew.length === 1) freeNew[0].old = freeOld[0];
  render();
  for (const p of pairs) if (!p.info && p.old) analyse(p);
}
async function analyse(p){
  p.info = {busy: true}; render();
  try {
    const od = await Deck.open(p.old), nd = await Deck.open(p.neu);
    const oi = await inventory(od, await od.slides()), ni = await inventory(nd, await nd.slides());
    const oc = [...oi.per.values()].reduce((a, b) => a + b, 0), nc = [...ni.per.values()].reduce((a, b) => a + b, 0);
    p.info = {old: oc, neu: nc};
  } catch (e) { p.info = {error: e.message || String(e)}; }
  render();
}
function render(){
  $("#c_pairsCard").hidden = !pairs.length;
  const li = (f, side, i) => `<li><span>${esc(f.name)}</span><button class="link" data-crm="${side}" data-i="${i}" aria-label="remove ${esc(f.name)}">remove</button></li>`;
  $("#c_listOld").innerHTML = oldFiles.map((f, i) => li(f, "old", i)).join("");
  $("#c_listNew").innerHTML = newFiles.map((f, i) => li(f, "new", i)).join("");
  $("#c_pairs").innerHTML = pairs.map((p, i) => {
    const opts = [`<option value="">— choose the old deck —</option>`].concat(oldFiles.map((o, j) =>
      `<option value="${j}" ${o === p.old ? "selected" : ""}>${esc(o.name)}</option>`)).join("");
    const inf = p.info;
    const cnt = !p.old ? `<span class="pill chk">no old deck</span>` : !inf ? "" : inf.busy ? `<span class="muted">reading…</span>` :
      inf.error ? `<span class="pill err">${esc(inf.error)}</span>` : `${inf.old} in old · ${inf.neu} in new`;
    const r = p.result;
    let res = "";
    if (r && r.busy) res = `<span class="pill run">${esc(r.busy)}</span>`;
    else if (r && r.error) res = `<span class="pill err">not done</span> <span class="small">${esc(r.error)}</span>`;
    else if (r) {
      const rp = r.rep;
      res = rp.notSame ? `<span class="pill err">not the same lesson</span> <details><summary>Report</summary>${reportHtml(p)}</details>` :
        `<span class="pill ${rp.lost.length ? "chk" : "ok"}">${rp.added} put back</span> <span class="pill ok" title="${esc(r.lang.summary)}">English (US)</span> ` +
        `<button data-cdl="${i}">Download</button>` +
        `<details><summary>Report</summary>${reportHtml(p)}</details>`;
    }
    return `<tr><td class="name"><b>${esc(p.neu.name)}</b></td><td><select data-pair="${i}" aria-label="old deck">${opts}</select></td><td>${cnt}</td><td>${res}</td></tr>`;
  }).join("");
  $("#c_dlall").hidden = pairs.filter(p => p.result && p.result.out).length < 2;
  $("#c_run").disabled = running || !pairs.some(p => p.old);
}
function reportHtml(p){
  const r = p.result, rp = r.rep;
  const lines = [];
  if (rp.notSame) return `<p class="small" style="color:var(--bad)">Only ${rp.matched} of ${rp.slides} old slides match a slide of the new deck, so these do not look like the same lesson. Nothing was put back - choose the right old deck for this new deck.</p>`;
  lines.push(`<p class="small">${rp.oldTotal} comment(s) in the old deck: <b>${rp.added}</b> put back, ${rp.already} already in the new deck` +
    (rp.moved ? `, ${rp.moved} fixed to their slide (the box they were on is not on the new slide)` : "") + `.</p>`);
  if (rp.rows.length) lines.push(`<div class="scroll"><table class="rep"><tr><th>Old slide</th><th>New slide</th><th>Found by</th><th>Old</th><th>Already there</th><th>Put back</th></tr>` +
    rp.rows.map(x => `<tr><td>${x.o.num}</td><td>${x.n.num}</td><td>${x.how}</td><td>${x.had}</td><td>${x.already}</td><td>${x.added}</td></tr>`).join("") + `</table></div>`);
  if (rp.lost.length) lines.push(`<p class="small" style="color:var(--warn)"><b>Not put back</b> (no matching slide in the new deck): ` +
    rp.lost.map(x => `old slide ${x.o.num} (${x.had} comment${x.had > 1 ? "s" : ""}, “${esc(x.o.text.slice(0, 60))}…”)`).join("; ") + `</p>`);
  lines.push(`<p class="small muted">Safety check: ${r.same} parts (slides, notes, layouts, masters, pictures…) are byte-for-byte the same as in your new deck. ` +
    `Only these parts were written: ${r.changed.map(esc).join(", ") || "none"}.</p>`);
  lines.push(`<p class="small muted">${esc(r.lang.summary)}</p>`);
  return lines.join("");
}
let running = false;
async function runAll(){
  if (running) return;
  running = true; render();
  try {
    if (!PPTM.isReady()) { say("Waiting for the converter to start (it sets the language to English (US))…"); await PPTM.whenReady(); }
    for (const p of pairs) {
      if (!p.old) continue;
      p.result = {busy: "putting back comments…"}; render();
      try {
        const od = await Deck.open(p.old), nd = await Deck.open(p.neu);
        const rep = await restore(od, nd, {});
        let b;
        if (rep.notSame) { p.result = {rep, same: 0, changed: []}; render(); continue; }
        b = rep.added ? await buildAndCheck(nd) : {out: new Uint8Array(nd.bytes), same: Object.keys(nd.zip.files).filter(n => !nd.zip.files[n].dir).length, changed: []};
        p.result = {busy: "English (US)…"}; render();
        // every deck handed out is English (United States) everywhere - only language tags change (checked)
        const buf = b.out.buffer.slice(b.out.byteOffset, b.out.byteOffset + b.out.byteLength);
        const en = await PPTM.rpc("language", {name: p.neu.name, data: buf}, [buf]);
        p.result = {rep, out: new Uint8Array(en.data), same: b.same, changed: b.changed, lang: en.info};
      } catch (e) { p.result = {error: e.message || String(e)}; console.error(e); }
      render();
    }
  } catch (e) { say(e.message || String(e), "bad"); }
  running = false; render();
  const done = pairs.filter(p => p.result && p.result.out);
  const put = done.reduce((a, p) => a + p.result.rep.added, 0);
  if (done.length) say(`Done: ${put} comment(s) put back in ${done.length} deck(s), all in English (US). Click Download.`, "good");
  else if (!$("#c_msg").textContent) say("Nothing was done.", "bad");
}

function addFiles(list, side){
  const into = side === "old" ? oldFiles : newFiles, other = side === "old" ? newFiles : oldFiles;
  for (const f of Array.from(list)) {
    if (!/\.pptx$/i.test(f.name)) { say(f.name + " is not a .pptx file - skipped.", "bad"); continue; }
    if (other.some(x => x.name === f.name && x.size === f.size)) {
      say(f.name + " is already in the " + (side === "old" ? "new" : "old") + " decks - not added twice.", "bad"); continue; }
    if (!into.some(x => x.name === f.name && x.size === f.size)) into.push(f);
  }
  rebuildPairs();
  if (!newFiles.length) say("Now add the new decks (step 2).");
  else if (!oldFiles.length) say("Now add the old decks (step 1).");
  else if (pairs.some(p => !p.old)) say("Choose the old deck for each new deck that has none.", "bad");
  else say("");
}
for (const side of ["old", "new"]) {
  const cap = side === "old" ? "Old" : "New";
  const zone = $("#c_drop" + cap), input = $("#c_files" + cap);
  zone.addEventListener("click", () => input.click());
  zone.addEventListener("keydown", e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); } });
  input.addEventListener("change", e => { addFiles(e.target.files, side); e.target.value = ""; });
  zone.addEventListener("dragover", e => { e.preventDefault(); zone.classList.add("over"); });
  zone.addEventListener("dragleave", () => zone.classList.remove("over"));
  zone.addEventListener("drop", e => { e.preventDefault(); zone.classList.remove("over"); addFiles(e.dataTransfer.files, side); });
}
$("#tab-comments").addEventListener("click", e => {
  const b = e.target.closest("button[data-crm]"); if (!b || running) return;
  const list = b.dataset.crm === "old" ? oldFiles : newFiles;
  list.splice(+b.dataset.i, 1);
  for (const p of pairs) if (p.old && !oldFiles.includes(p.old)) { p.old = null; p.info = null; p.result = null; }
  rebuildPairs();
});
$("#c_pairs").addEventListener("change", e => {
  const s = e.target.closest("select[data-pair]"); if (!s) return;
  const p = pairs[+s.dataset.pair];
  p.old = s.value === "" ? null : oldFiles[+s.value]; p.info = null; p.result = null;
  render(); if (p.old) analyse(p);
});
$("#c_pairs").addEventListener("click", e => {
  const b = e.target.closest("button[data-cdl]"); if (!b) return;
  const p = pairs[+b.dataset.cdl]; PPTM.saveFile(p.neu.name, p.result.out, PPTX, say);
});
$("#c_run").addEventListener("click", runAll);
$("#c_clear").addEventListener("click", () => { if (running) return; oldFiles = []; newFiles = []; pairs = []; render(); say(""); });
$("#c_dlall").addEventListener("click", async () => {
  const z = new JSZip();
  for (const p of pairs) if (p.result && p.result.out) z.file(p.neu.name, p.result.out);
  PPTM.saveFile(PPTM.stampName("decks_with_comments", ".zip"), await z.generateAsync({type: "uint8array", compression: "STORE"}), "application/zip", say);
});
render();
})();
