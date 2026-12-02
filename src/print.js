import { createBarcodeDataUrl, normalisePreferences } from "./converter.js";

// Text from the CSV is always assigned with textContent, never interpreted as HTML.
export function renderRunSheets(container, manifest, fileName, preferences) {
  const options = normalisePreferences(preferences);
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
    title.colSpan = options.includeItems ? 7 : 6;
    title.append(make("h1", `Load Manifest — ${vehicle.name}`));
    const date = vehicle.orders.find((order) => order.scheduledDate)?.scheduledDate;
    title.append(make("p", `${vehicle.orders.length} orders${date ? ` · Scheduled ${date.toLocaleDateString("en-GB")}` : ""} · ${fileName}`));
    titleRow.append(title);
    head.append(titleRow);
    const headings = make("tr");
    for (const label of ["Order barcode", "Notes", "Order ID", "Customer (last stop)", "Total weight", "Total Items", ...(options.includeItems ? ["Items"] : [])]) {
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
      for (const value of [order.notes, order.orderId, order.customer, order.totalWeight === null ? "" : order.totalWeight.toLocaleString("en-GB", { minimumFractionDigits: 2, maximumFractionDigits: 2 }), order.totalQuantity ?? "", ...(options.includeItems ? [order.items] : [])]) {
        row.append(make("td", String(value)));
      }
      body.append(row);
    }
    table.append(body);
    section.append(table);
    fragment.append(section);
  }
  container.replaceChildren(fragment);
}
