import { checkRunDate, tomorrowKey } from "./run-date.js";
import { fetchManifestLink, resolveManifestLink } from "./link.js";
import { renderRunSheets } from "./print.js";
import "./styles.css";
import {
  DEFAULT_PREFERENCES,
  buildManifestWorkbook,
  normalisePreferences,
  parseManifest
} from "./converter.js";

const SETTINGS_KEY = "manifest-converter-web-preferences-v1";

const elements = {
  runDate: document.querySelector("#run-date"),
  linkForm: document.querySelector("#link-form"),
  linkInput: document.querySelector("#manifest-link"),
  loadLink: document.querySelector("#load-link"),
  linkFallback: document.querySelector("#link-fallback"),
  downloadLink: document.querySelector("#download-link"),
  fileInput: document.querySelector("#file-input"),
  fileTrigger: document.querySelector("#file-trigger"),
  fileSummary: document.querySelector("#file-summary"),
  fileName: document.querySelector("#file-name"),
  fileMeta: document.querySelector("#file-meta"),
  removeFile: document.querySelector("#remove-file"),
  printButton: document.querySelector("#print-button"),
  printSheets: document.querySelector("#print-sheets"),
  convertButton: document.querySelector("#convert-button"),
  convertButtonLabel: document.querySelector("#convert-button-label"),
  statusPanel: document.querySelector("#status-panel"),
  statusTitle: document.querySelector("#status-title"),
  statusMessage: document.querySelector("#status-message"),
  preferencesForm: document.querySelector("#preferences-form"),
  bulkyKeywords: document.querySelector("#bulky-keywords"),
  resetPreferences: document.querySelector("#reset-preferences"),
  preferenceStatus: document.querySelector("#preference-status")
};

let selectedFile = null;
let parsedManifest = null;
let preferences = loadPreferences();
let preferenceStatusTimer = null;

applyPreferencesToForm(preferences);
elements.runDate.value = tomorrowKey();
elements.runDate.addEventListener("change", () => {
  elements.printSheets.replaceChildren();
  if (selectedFile) reviewSelectedFile(selectedFile);
});

elements.linkForm.addEventListener("submit", loadManifestFromLink);

elements.fileTrigger.addEventListener("click", () => elements.fileInput.click());
elements.fileInput.addEventListener("change", () => selectFile(elements.fileInput.files[0]));
elements.removeFile.addEventListener("click", clearSelectedFile);
elements.printButton.addEventListener("click", printSelectedFile);
elements.convertButton.addEventListener("click", convertSelectedFile);

for (const eventName of ["dragenter", "dragover"]) {
  elements.fileTrigger.addEventListener(eventName, (event) => {
    event.preventDefault();
    elements.fileTrigger.classList.add("is-dragging");
  });
}

for (const eventName of ["dragleave", "drop"]) {
  elements.fileTrigger.addEventListener(eventName, (event) => {
    event.preventDefault();
    elements.fileTrigger.classList.remove("is-dragging");
  });
}

elements.fileTrigger.addEventListener("drop", (event) => {
  selectFile(event.dataTransfer.files[0]);
});

elements.preferencesForm.addEventListener("input", () => {
  preferences = preferencesFromForm();
  localStorage.setItem(SETTINGS_KEY, JSON.stringify(preferences));
  announcePreferencesSaved();

  if (selectedFile) {
    reviewSelectedFile(selectedFile);
  }
});

elements.resetPreferences.addEventListener("click", () => {
  preferences = normalisePreferences(DEFAULT_PREFERENCES);
  applyPreferencesToForm(preferences);
  localStorage.setItem(SETTINGS_KEY, JSON.stringify(preferences));
  announcePreferencesSaved("Defaults restored");

  if (selectedFile) {
    reviewSelectedFile(selectedFile);
  }
});

async function loadManifestFromLink(event) {
  event.preventDefault();
  const originalLink = elements.linkInput.value.trim();
  elements.linkFallback.hidden = true;
  try {
    resolveManifestLink(originalLink);
  } catch (error) {
    clearSelectedFile();
    setStatus("error", "Check the report link", messageFromError(error));
    elements.linkInput.focus();
    return;
  }
  clearSelectedFile();
  elements.downloadLink.href = originalLink;
  setBusy(true, "Loading manifest…");
  setStatus("working", "Loading the report", "Contacting Bringg. Your link is not saved by this app.");
  try {
    const text = await fetchManifestLink(originalLink);
    const file = new File([text], "Bringg_manifest.csv", { type: "text/csv" });
    await selectFile(file);
    if (!parsedManifest) elements.linkFallback.hidden = false;
    else elements.linkInput.value = "";
  } catch (error) {
    elements.linkFallback.hidden = false;
    setStatus("error", "Download the CSV instead", error instanceof TypeError
      ? "The browser could not load this report directly. Use Download CSV from email link, then choose the downloaded file below."
      : messageFromError(error));
  } finally {
    setBusy(false);
  }
}

async function selectFile(file) {
  if (!file) return;

  if (!file.name.toLocaleLowerCase("en-GB").endsWith(".csv")) {
    clearSelectedFile();
    setStatus("error", "CSV required", "Select a file with a .csv extension.");
    return;
  }

  elements.linkFallback.hidden = true;
  elements.printSheets.replaceChildren();
  selectedFile = file;
  elements.fileName.textContent = file.name;
  elements.fileMeta.textContent = formatFileSize(file.size);
  elements.fileSummary.hidden = false;
  await reviewSelectedFile(file);
}

async function reviewSelectedFile(file) {
  setBusy(true, "Checking manifest…");

  try {
    const csvText = await file.text();
    if (file !== selectedFile) return;
    parsedManifest = parseManifest(csvText, preferences);
    elements.fileMeta.textContent = [
      formatFileSize(file.size),
      `${parsedManifest.orderCount} ${pluralise(parsedManifest.orderCount, "order")}`,
      `${parsedManifest.vehicleCount} ${pluralise(parsedManifest.vehicleCount, "vehicle")}`
    ].join(" · ");
    const check = checkRunDate(parsedManifest, elements.runDate.value);
    const displayDates = check.dates.map((date) => date.split("-").reverse().join("/"));
    if (check.matches) {
      setStatus("ready", "Date checked — ready to print", `${parsedManifest.orderCount} orders across ${parsedManifest.vehicleCount} vehicles. Run date: ${displayDates.join(", ")}.`);
    } else {
      setStatus("error", "Check the run date before printing", `${displayDates.length ? `CSV run date: ${displayDates.join(", ")}.` : "No valid run dates found in the CSV."} ${check.missing ? `${check.missing} orders have no readable date. ` : ""}Choose the correct report or change the expected run date above. Printing is paused.`);
    }
  } catch (error) {
    parsedManifest = null;
    elements.printButton.disabled = true;
    elements.printSheets.replaceChildren();
    elements.convertButton.disabled = true;
    setStatus("error", "Manifest could not be read", messageFromError(error));
  } finally {
    setBusy(false);
  }
}

async function printSelectedFile() {
  if (!selectedFile || !parsedManifest || !checkRunDate(parsedManifest, elements.runDate.value).matches) return;
  setBusy(true, "Preparing run sheets…");
  setStatus("working", "Preparing all run sheets", "Creating vehicle sheets and barcodes on this device.");
  try {
    await nextPaint();
    renderRunSheets(elements.printSheets, parsedManifest, selectedFile.name, preferences);
    await Promise.all([...elements.printSheets.querySelectorAll("img")].map((img) => img.decode()));
    await nextPaint();
    window.print();
    setStatus("success", "Run sheets ready", "If you cancelled printing, click Print all run sheets to try again.");
  } catch (error) {
    elements.printSheets.replaceChildren();
    setStatus("error", "Could not prepare printing", messageFromError(error));
  } finally {
    setBusy(false);
  }
}

async function convertSelectedFile() {
  if (!selectedFile || !parsedManifest) return;

  setBusy(true, "Creating workbook…");
  setStatus(
    "working",
    "Creating the Excel workbook",
    "Building vehicle sheets and Code128 barcodes on this device."
  );

  try {
    await nextPaint();
    const result = await buildManifestWorkbook(
      parsedManifest,
      selectedFile.name,
      preferences
    );
    downloadBuffer(result.buffer, result.outputFileName);
    setStatus(
      "success",
      "Workbook downloaded",
      `${result.outputFileName} is ready in your Downloads folder.`
    );
  } catch (error) {
    setStatus("error", "Conversion failed", messageFromError(error));
  } finally {
    setBusy(false);
  }
}

function clearSelectedFile() {
  selectedFile = null;
  parsedManifest = null;
  elements.fileInput.value = "";
  elements.fileSummary.hidden = true;
  elements.convertButton.disabled = true;
  elements.printButton.disabled = true;
  elements.printSheets.replaceChildren();
  setStatus("neutral", "No manifest selected", "Choose a CSV to review it before conversion.");
  elements.fileTrigger.focus();
}

function setBusy(isBusy, label) {
  elements.convertButton.classList.toggle("is-busy", isBusy);
  elements.convertButton.disabled = isBusy || !parsedManifest;
  elements.printButton.disabled = isBusy || !parsedManifest || !checkRunDate(parsedManifest, elements.runDate.value).matches;
  elements.runDate.disabled = isBusy;
  elements.linkInput.disabled = isBusy;
  elements.loadLink.disabled = isBusy;
  elements.loadLink.textContent = isBusy ? "Please wait…" : "Load manifest from link";
  elements.resetPreferences.disabled = isBusy;
  elements.fileTrigger.disabled = isBusy;
  elements.removeFile.disabled = isBusy;
  elements.preferencesForm.querySelectorAll("input, textarea").forEach((control) => {
    control.disabled = isBusy;
  });
  elements.convertButtonLabel.textContent = isBusy ? label : "Download Excel copy (optional)";
}

function setStatus(kind, title, message) {
  elements.statusPanel.dataset.kind = kind;
  elements.statusTitle.textContent = title;
  elements.statusMessage.textContent = message;
}

function preferencesFromForm() {
  const data = new FormData(elements.preferencesForm);
  return normalisePreferences({
    bulkyItemsFirst: data.has("bulkyItemsFirst"),
    bulkyKeywords: elements.bulkyKeywords.value.split(/\r?\n/),
    includeBulkPickNote: data.has("includeBulkPickNote"),
    includeTradeRedeliveryNote: data.has("includeTradeRedeliveryNote"),
    includeItems: data.has("includeItems"),
    addDeliveryBorders: true
  });
}

function applyPreferencesToForm(value) {
  const options = normalisePreferences(value);
  for (const name of [
    "bulkyItemsFirst",
    "includeBulkPickNote",
    "includeTradeRedeliveryNote",
    "includeItems"
  ]) {
    elements.preferencesForm.elements[name].checked = options[name];
  }
  elements.bulkyKeywords.value = options.bulkyKeywords.join("\n");
}

function loadPreferences() {
  try {
    const stored = JSON.parse(localStorage.getItem(SETTINGS_KEY));
    return normalisePreferences(stored ?? DEFAULT_PREFERENCES);
  } catch {
    return normalisePreferences(DEFAULT_PREFERENCES);
  }
}

function announcePreferencesSaved(message = "Preferences saved") {
  window.clearTimeout(preferenceStatusTimer);
  elements.preferenceStatus.textContent = message;
  preferenceStatusTimer = window.setTimeout(() => {
    elements.preferenceStatus.textContent = "";
  }, 1800);
}

function downloadBuffer(buffer, fileName) {
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function formatFileSize(bytes) {
  if (bytes < 1024) return `${bytes} bytes`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function pluralise(count, word) {
  return count === 1 ? word : `${word}s`;
}

function messageFromError(error) {
  return error instanceof Error ? error.message : "An unexpected error occurred.";
}

function nextPaint() {
  return new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)));
}
