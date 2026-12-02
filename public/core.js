// PPT Template Migrator - browser back end. Loads Python (Pyodide) and the converter, then answers requests
// from the page. Runs inside worker.js (so the page stays responsive) or, if a worker cannot start, in the page.
"use strict";
const PPTM_PYODIDE = "https://cdn.jsdelivr.net/pyodide/v0.29.3/full/";

function pptmFromBase64(text) {
  const bin = atob(text.replace(/\s+/g, ""));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function pptmDirname(p) { return p.slice(0, p.lastIndexOf("/")) || "/"; }

async function pptmStart(base, pyodideBase, progress) {
  pyodideBase = pyodideBase || PPTM_PYODIDE;
  progress("Starting Python in your browser…");
  if (typeof loadPyodide === "undefined") {
    if (typeof importScripts === "function") importScripts(pyodideBase + "pyodide.js");
    else throw new Error("Python could not be loaded");
  }
  const py = await loadPyodide({ indexURL: pyodideBase });
  progress("Loading the XML library…");
  await py.loadPackage(["lxml"]);
  progress("Loading the converter…");
  const get = async (rel) => {
    const r = await fetch(new URL(rel, base).href);
    if (r.status === 401) throw new Error("You are signed out (a sign-in lasts 12 hours). Reload the page and sign in again.");
    if (!r.ok) throw new Error("Could not load " + rel + " (" + r.status + ")");
    return r;
  };
  const man = await (await get("files.json")).json();
  const code = await (await get(man.code)).json();
  const mk = (dir) => { try { py.FS.mkdirTree(dir); } catch (e) { /* exists */ } };
  for (const [path, text] of Object.entries(code)) { mk(pptmDirname(path)); py.FS.writeFile(path, text); }
  for (const f of man.fonts) {
    mk(pptmDirname(f.path));
    py.FS.writeFile(f.path, new Uint8Array(await (await get(f.url)).arrayBuffer()));
  }
  py.runPython("import sys\nif '/app' not in sys.path: sys.path.insert(0, '/app')");
  const mod = py.pyimport("ppt_migrator.browser");
  const call = (name, args) => {
    const out = JSON.parse(mod.call(name, JSON.stringify(args || {})));
    if (out && out.error && !out.items && !out.templates) throw new Error(out.error);
    return out;
  };
  call("init", { bundled: man.templates.map(t => ({ strand: t.strand, band: t.band, lang: t.lang, path: t.path })) });
  const exists = (p) => { try { return py.FS.analyzePath(p).exists; } catch (e) { return false; } };
  return { py, man, call, get, mk, exists, progress };
}

// one request from the page -> [result, transferable buffers]
async function pptmHandle(be, op, a) {
  const { py, call } = be;
  a = a || {};
  if (op === "state") return [call("state")];
  if (op === "addFile") {
    const dir = "/app/work/uploads/" + Math.random().toString(36).slice(2, 10);
    be.mk(dir);
    const safe = (a.name || "deck.pptx").replace(/[\\/:*?"<>|\x00-\x1f]/g, "_");
    const path = dir + "/" + safe;
    py.FS.writeFile(path, new Uint8Array(a.data));
    return [call("add_file", { path, name: a.name, rel: a.rel })];
  }
  if (op === "convert") {
    const need = call("needed_template", a);
    if (need.path && !be.exists(need.path)) {
      const t = be.man.templates.find(x => x.path === need.path);
      if (t) {
        be.progress("Fetching the " + t.strand + " " + t.band + (t.lang === "es" ? " Spanish" : " English") + " template…");
        const buf = t.b64 ? pptmFromBase64(await (await be.get(t.url)).text())
                          : new Uint8Array(await (await be.get(t.url)).arrayBuffer());
        be.mk(pptmDirname(t.path));
        py.FS.writeFile(t.path, buf);
      }
    }
    be.progress("");
    return [call("convert", a)];
  }
  if (op === "report") return [call("report", a)];
  if (op === "download" || op === "zipAll") {
    const out = call(op === "download" ? "output" : "zip_all", a);
    const data = py.FS.readFile(out.path);           // Uint8Array copied out of the Python memory
    if (op === "zipAll") { try { py.FS.unlink(out.path); } catch (e) { /* ignore */ } }
    return [{ name: out.name, data: data.buffer }, [data.buffer]];
  }
  if (op === "language") {                       // one deck -> English (United States) everywhere
    const dir = "/app/work/lang/" + Math.random().toString(36).slice(2, 10);
    be.mk(dir);
    const path = dir + "/" + (a.name || "deck.pptx").replace(/[\\/:*?"<>|\x00-\x1f]/g, "_");
    py.FS.writeFile(path, new Uint8Array(a.data));
    let info;
    try { info = call("language", { path }); }
    finally { try { py.FS.unlink(path); } catch (e) { /* ignore */ } }
    const data = py.FS.readFile(info.path);
    try { py.FS.unlink(info.path); py.FS.rmdir(dir); } catch (e) { /* ignore */ }
    delete info.path;
    return [{ name: a.name, data: data.buffer, info }, [data.buffer]];
  }
  if (op === "remove" || op === "clear") return [call(op, a)];
  if (op === "setLabels") return [call("set_labels", a)];
  if (op === "addTemplate") {
    const dir = "/app/work/my_templates";
    be.mk(dir);
    const path = dir + "/" + (a.name || "template.pptx").replace(/[\\/:*?"<>|\x00-\x1f]/g, "_");
    py.FS.writeFile(path, new Uint8Array(a.data));
    return [call("add_template", { path })];
  }
  throw new Error("unknown request " + op);
}
