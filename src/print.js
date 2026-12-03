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
