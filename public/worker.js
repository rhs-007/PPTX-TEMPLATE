// Runs the converter away from the page, so the page stays responsive while a deck converts.
"use strict";
importScripts("core.js");
let backend = null;
self.onmessage = async (e) => {
  const { id, op, args } = e.data || {};
  try {
    if (op === "start") {
      backend = pptmStart(new URL("./", self.location.href).href, args && args.pyodideBase,
                          (msg) => self.postMessage({ progress: msg }));
      await backend;
      self.postMessage({ id, ok: true, res: { started: true } });
      return;
    }
    if (!backend) throw new Error("not started");
    const be = await backend;
    const [res, transfer] = await pptmHandle(be, op, args);
    self.postMessage({ id, ok: true, res }, transfer || []);
  } catch (err) {
    self.postMessage({ id, ok: false, error: String((err && err.message) || err) });
  }
};
