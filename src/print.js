import { createBarcodeDataUrl, getManifestColumns } from "./converter.js";

// Text from the CSV is always assigned with textContent, never interpreted as HTML.
export function renderRunSheets(container, manifest, fileName, preferences) {
  const columns = getManifestColumns(manifest, preferences);
  const fragment = document.createDocumentFragment();
  const make = (tag, text) => {
    const node = document.createElement(tag);
    if (text !== undefined) node.textContent = text;
    return node;
  };
  for (const vehicle of manifest.vehicles) {
    const section = make("section");
    section.className = "run-sheet";
    const table = make("table");
    const head = make("thead");
    const titleRow = make("tr");
    const title = make("th");
    title.colSpan = columns.length;
    title.append(make("h1", `${manifest.sourceFormat === "dispatch" ? "Dispatch Report" : "Load Manifest"} — ${vehicle.name}`));
    const date = vehicle.orders.find((order) => order.scheduledDate)?.scheduledDate;
    title.append(make("p", `${vehicle.orders.length} orders${date ? ` · Scheduled ${date.toLocaleDateString("en-GB")}` : ""} · ${fileName}`));
    titleRow.append(title);
    head.append(titleRow);
    const headings = make("tr");
    for (const { header: label } of columns) {
      const cell = make("th", label);
      cell.scope = "col";
      headings.append(cell);
    }
    head.append(headings);
    table.append(head);
    const body = make("tbody");
    for (const order of vehicle.orders) {
      const row = make("tr");
      const barcode = make("td");
      if (order.orderId) {
        const image = make("img");
        image.src = createBarcodeDataUrl(order.orderId);
        image.alt = `Order ${order.orderId}`;
        barcode.append(image);
      }
      row.append(barcode);
      for (const column of columns.slice(1)) {
        const value = column.value(order);
        const text = value === null || value === undefined ? "" : typeof value === "number"
          ? value.toLocaleString("en-GB", column.header === "Total weight" ? { minimumFractionDigits: 2, maximumFractionDigits: 2 } : {})
          : String(value);
        row.append(make("td", text));
      }
      body.append(row);
    }
    table.append(body);
    section.append(table);
    fragment.append(section);
  }
  container.replaceChildren(fragment);
}


// Measure after images decode, using the same typography and width as printing.
// Leave 10mm spare inside the printable height for rounding/printer differences.
export function fitRunSheetsToPage(container) {
  container.classList.add("is-measuring");
  const measure = document.createElement("div");
  measure.className = "print-page-measure";
  container.append(measure);
  try {
    const targetHeight = measure.getBoundingClientRect().height;
    if (!targetHeight) throw new Error("The print layout could not be measured. Refresh the page and try again.");
    for (const table of container.querySelectorAll(".run-sheet table")) {
      const applyScale = (scale) => {
        table.style.zoom = String(scale);
        table.style.width = `${100 / scale}%`;
        return table.getBoundingClientRect().height;
      };
      if (applyScale(1) > targetHeight) {
        // Find the largest readable scale that fits, allowing for text reflow.
        let lower = 0;
        let upper = 1;
        for (let attempt = 0; attempt < 12; attempt += 1) {
          const candidate = (lower + upper) / 2;
          if (applyScale(candidate) <= targetHeight) lower = candidate;
          else upper = candidate;
        }
        if (!lower) throw new Error("This run sheet is too large to fit. Try the Excel download instead.");
        applyScale(lower * 0.995);
      }
      if (table.getBoundingClientRect().height > targetHeight + 1) {
        throw new Error("This run sheet could not be fitted to one page. Try the Excel download instead.");
      }
    }
  } finally {
    measure.remove();
    container.classList.remove("is-measuring");
  }
}
