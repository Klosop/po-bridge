// PO Bridge web app: loads Pyodide, mounts the converter package, and calls bridge.py.
(() => {
  "use strict";

  const PY_FILES = ["__init__.py", "xlsxio.py", "xml_format.py", "shop.py", "item_format.py"];
  const $ = (sel, root = document) => root.querySelector(sel);
  const files = {}; // input key -> File

  // ---- runtime ------------------------------------------------------------
  const runtimeEl = $("#runtime");
  const setRuntime = (state, text) => {
    runtimeEl.dataset.state = state;
    $("#runtime-text").textContent = text;
  };

  const pyReady = (async () => {
    const pyodide = await loadPyodide();
    pyodide.FS.mkdirTree("/app/accurate5_converter");
    await Promise.all(PY_FILES.map(async (name) => {
      const res = await fetch(`py/accurate5_converter/${name}`);
      if (!res.ok) throw new Error(`Missing ${name}`);
      pyodide.FS.writeFile(`/app/accurate5_converter/${name}`, await res.text());
    }));
    const bridge = await (await fetch("bridge.py")).text();
    pyodide.FS.writeFile("/app/bridge.py", bridge);
    pyodide.runPython("import sys; sys.path.insert(0, '/app')");
    return { pyodide, bridge: pyodide.pyimport("bridge") };
  })();

  pyReady.then(
    () => setRuntime("ready", "Ready · runs locally"),
    (err) => { setRuntime("error", "Python failed to load"); showError(String(err)); },
  );

  async function call(fn, ...args) {
    const { pyodide, bridge } = await pyReady;
    const converted = args.map((a) => (a instanceof Uint8Array ? pyodide.toPy(a) : a));
    const out = JSON.parse(bridge[fn](...converted));
    converted.forEach((a) => a?.destroy?.());
    return out;
  }

  const bytesOf = async (file) => new Uint8Array(await file.arrayBuffer());

  // ---- tabs ---------------------------------------------------------------
  document.querySelectorAll(".tabs button").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".tabs button").forEach((b) => b.setAttribute("aria-selected", String(b === btn)));
      document.querySelectorAll(".panel").forEach((p) => (p.hidden = p.dataset.panel !== btn.dataset.tab));
      $("#result").hidden = true;
    });
  });

  // ---- file inputs (click or drop) -----------------------------------------
  function setFile(key, file) {
    files[key] = file;
    const drop = document.querySelector(`[data-input="${key}"]`);
    drop.classList.toggle("filled", !!file);
    $(".drop-file", drop).textContent = file ? file.name : "";
  }

  document.querySelectorAll(".drop").forEach((drop) => {
    const key = drop.dataset.input;
    const input = $("input", drop);
    input.addEventListener("change", () => setFile(key, input.files[0]));
    drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
    drop.addEventListener("dragleave", () => drop.classList.remove("over"));
    drop.addEventListener("drop", (e) => {
      e.preventDefault();
      drop.classList.remove("over");
      if (e.dataTransfer.files[0]) setFile(key, e.dataTransfer.files[0]);
    });
  });

  // ---- samples ------------------------------------------------------------
  async function sample(name) {
    const res = await fetch(`samples/${name}`);
    return new File([await res.blob()], name);
  }

  const SAMPLES = {
    po: async () => {
      setFile("po-shop", await sample("shop-report.xlsx"));
      setFile("po-ref", await sample("po-reference.xml"));
      $("#po-pono").value ||= "2001";
    },
    items: async () => {
      setFile("items-shop", await sample("shop-report.xlsx"));
      setFile("items-ref", await sample("item-reference.xml"));
    },
    roundtrip: async () => setFile("rt-xml", await sample("po-reference.xml")),
  };
  document.querySelectorAll("[data-sample]").forEach((btn) =>
    btn.addEventListener("click", () => SAMPLES[btn.dataset.sample]()));

  // ---- actions ------------------------------------------------------------
  const need = (...keys) => {
    const missing = keys.filter((k) => !files[k]);
    if (missing.length) throw new Error("Choose " + missing.map((k) => $(`[data-input="${k}"] .drop-title`).textContent.toLowerCase()).join(" and ") + " first.");
  };

  const ACTIONS = {
    po: async () => {
      need("po-shop", "po-ref");
      return ["po", await call("purchase_orders",
        files["po-shop"].name, await bytesOf(files["po-shop"]),
        files["po-ref"].name, await bytesOf(files["po-ref"]),
        $("#po-pono").value, $("#po-date").value, $("#po-branch").value)];
    },
    items: async () => {
      need("items-shop", "items-ref");
      return ["items", await call("item_master",
        files["items-shop"].name, await bytesOf(files["items-shop"]),
        files["items-ref"].name, await bytesOf(files["items-ref"]),
        $("#items-branch").value, $("#items-template").value, $("#items-existing").checked)];
    },
    x2e: async () => {
      need("rt-xml");
      return ["x2e", await call("xml_to_excel", files["rt-xml"].name, await bytesOf(files["rt-xml"]))];
    },
    e2x: async () => {
      need("rt-xlsx");
      return ["e2x", await call("excel_to_xml", files["rt-xlsx"].name, await bytesOf(files["rt-xlsx"]), $("#rt-branch").value)];
    },
  };

  document.querySelectorAll("[data-run]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const label = btn.textContent;
      btn.disabled = true;
      btn.textContent = runtimeEl.dataset.state === "ready" ? "Working…" : "Loading Python…";
      try {
        const [kind, out] = await ACTIONS[btn.dataset.run]();
        if (!out.ok) throw new Error(out.error);
        showResult(kind, out);
      } catch (err) {
        showError(err.message || String(err));
      } finally {
        btn.disabled = false;
        btn.textContent = label;
      }
    });
  });

  // ---- results ------------------------------------------------------------
  const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const kb = (n) => (n < 1024 ? `${n} B` : `${(n / 1024).toFixed(1)} KB`);
  const stat = (value, label) => `<div class="stat"><strong>${esc(value)}</strong><span>${esc(label)}</span></div>`;
  let urls = [];

  function fileLinks(list) {
    urls.forEach(URL.revokeObjectURL);
    urls = [];
    return `<ul class="files">${list.map((f) => {
      const bin = Uint8Array.from(atob(f.b64), (c) => c.charCodeAt(0));
      const type = f.name.endsWith(".xml") ? "application/xml" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
      const url = URL.createObjectURL(new Blob([bin], { type }));
      urls.push(url);
      return `<li><a href="${url}" download="${esc(f.name)}"><span>⬇ ${esc(f.name)}</span><span class="size">${kb(f.size)}</span></a></li>`;
    }).join("")}</ul>`;
  }

  function itemsTable(items) {
    if (!items?.length) return "";
    const cell = (v) => `<td class="num${Number(v) > 0 ? "" : " zero"}">${esc(v || "–")}</td>`;
    return `<h2>Rows read from the report</h2><div class="table-wrap"><table>
      <thead><tr><th>Row</th><th>Category</th><th>Item no.</th><th>Description</th><th class="num">Qty</th><th class="num">Reorder</th></tr></thead>
      <tbody>${items.map((i) => `<tr><td>${i.row}</td><td>${esc(i.category)}</td><td>${esc(i.itemNo)}</td><td class="desc">${esc(i.description)}</td>${cell(i.quantity)}${cell(i.reorderQty)}</tr>`).join("")}</tbody>
    </table></div>`;
  }

  function showResult(kind, out) {
    const s = out.summary;
    let stats = "";
    let title = "Done";
    if (kind === "po") {
      title = "Purchase orders ready";
      stats = stat(s.items.length, "item rows found") + stat(`${s.purchaseLines} lines`, `PO ${s.purchasePono}`) +
        (s.repurchaseLines ? stat(`${s.repurchaseLines} lines`, `Repurchase PO ${s.repurchasePono}`) : stat("–", "no Reorder Qty")) +
        stat(s.reportDate || "–", "report date");
    } else if (kind === "items") {
      title = "Item XML ready";
      stats = stat(s.items.length, "item rows found") + stat(s.created, "new items") + stat(s.items.length - s.created, "already in reference");
    } else if (kind === "x2e") {
      title = "Excel template ready";
      stats = stat(s.headerFields, "header fields") + stat(s.lineFields, "line fields") + stat(s.lines, "item lines");
    } else {
      title = "Accurate XML ready";
    }
    const warnings = out.warnings.length
      ? `<div class="warnings"><strong>Check before importing:</strong><ul>${out.warnings.map((w) => `<li>${esc(w)}</li>`).join("")}</ul></div>` : "";
    const el = $("#result");
    el.className = "result";
    el.innerHTML = `<h2>${title}</h2>${stats ? `<div class="stats">${stats}</div>` : ""}${warnings}${fileLinks(out.files)}${itemsTable(s.items)}`;
    el.hidden = false;
    el.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }

  function showError(message) {
    const el = $("#result");
    el.className = "result error";
    el.innerHTML = `<h2>Couldn't convert</h2><p>${esc(message)}</p>`;
    el.hidden = false;
  }
})();
