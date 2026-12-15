"use strict";

async function start() {
  importScripts("./pyodide.js");
  const base = new URL(".", self.location.href).href;
  const [python, response] = await Promise.all([
    loadPyodide({indexURL: base}),
    fetch(new URL("volume.py" + new URL(self.location.href).search, base))
  ]);
  if (!response.ok) throw new Error("Could not load volume.py");
  python.FS.writeFile("volume.py", new Uint8Array(await response.arrayBuffer()));
  const calculate = python.runPython(`
import json
from volume import calculate

def browser_report(text):
    try:
        report = calculate(text)
    except ValueError as error:
        return json.dumps({"error": str(error)})
    total, blr, dal = report.regions()
    gs = report.gs()
    return json.dumps({
        "rows": report.rows, "count": report.total.trades,
        "other": report.total.trades - report.blr.trades - report.dal.trades,
        "aging": [total + [""], blr, dal],
        "activity": [gs[:2], gs[2:4], gs[4:]],
        "c": report.table1(), "t": "\\t".join(gs)
    })

browser_report
`);
  self.onmessage = ({data}) => {
    try {
      self.postMessage({id: data.id, result: JSON.parse(calculate(data.text))});
    } catch {
      self.postMessage({id: data.id, result: {error: "Calculation failed. Check the pasted range and try again."}});
    }
  };
  self.postMessage({ready:true});
}
start().catch(() => self.postMessage({failed:true}));
