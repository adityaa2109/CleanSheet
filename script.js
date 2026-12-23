"use strict";

// Keep this copy identical to sample-messy.csv. Reading a neighbouring file
// with fetch can fail when someone opens index.html directly from disk.
const sampleCsv = `Customer ID, Full Name ,City,City,Join Date,Phone,,Notes
00017,  Anaya   Joshi  ,Nashik,नाशिक,31/01/2026,09900000001,,नमस्कार
00017,  Anaya   Joshi  ,Nashik,नाशिक,31/01/2026,09900000001,,नमस्कार
,,,,,,,
00018,Ravi Verma,Delhi,दिल्ली,03/04/2026,09900000002,,"नमस्ते, दुनिया"
00019,  सई पाटील ,Pune,पुणे,2026-02-28,09900000003,,मराठी मजकूर
00020,Kabir Das,Surat,सूरत,31/02/2026,09900000004,,=2+3
00021,Sana Shah,Mumbai,मुंबई,12/25/2026,09900000005,,"First line
Second line"
00022,KABIR DAS,Surat,सूरत,not a date,09900000006,,  Call   later
`;

const core = window.CleanSheetCore;
const themeKey = "cleansheet-theme";
const byId = id => document.getElementById(id);
const picker = byId("picker");
const dropZone = byId("drop-zone");
const chooseButton = byId("choose");
const themeButton = byId("theme");
const notice = byId("notice");
const error = byId("error");

let active = null;
let busy = false;

function initialTheme() {
  try {
    const saved = localStorage.getItem(themeKey);
    if (saved === "dark" || saved === "light") return saved;
  } catch {
    // Some browsers block storage for local files or private tabs.
  }
  return window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
}

function setTheme(theme) {
  document.documentElement.dataset.theme = theme;
  const label = theme === "dark" ? "Switch to light mode" : "Switch to dark mode";
  themeButton.setAttribute("aria-label", label);
  themeButton.title = label;
}

function switchTheme() {
  const theme = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
  setTheme(theme);
  try {
    localStorage.setItem(themeKey, theme);
  } catch {
    // The button still works for the current tab.
  }
}

function fileType(file) {
  return file.name.split(".").pop().toUpperCase();
}

function readableSize(bytes) {
  if (bytes < 1000) return bytes + (bytes === 1 ? " byte" : " bytes");
  if (bytes < 1_000_000) return (bytes / 1000).toFixed(1) + " KB";
  return (bytes / 1_000_000).toFixed(2) + " MB";
}

function selectionError(files) {
  if (files.length !== 1) return "Choose just one CSV or XLSX file at a time.";
  const file = files[0];
  if (!/\.(csv|xlsx)$/i.test(file.name)) {
    return "Unsupported file. Choose a .csv or .xlsx file.";
  }
  if (file.size === 0) return "This file is empty. Choose a spreadsheet that contains data.";
  if (file.size > core.limits.bytes) return "This file is too large. Choose a file of 10 MB or less.";
  return "";
}

const actions = ["quick", "trim", "duplicates", "empty", "names", "dates"];
const sheetSelect = byId("sheet");
const dateDialog = byId("date-dialog");
const grid = byId("grid");
function updateButtons() {
  for (const id of [...actions, "csv", "xlsx", "remove", "sheet"]) {
    byId(id).disabled = busy || !active;
  }
  for (const id of ["choose", "sample"]) byId(id).disabled = busy;
  byId("undo").disabled = busy || !active?.session.canUndo;
  byId("reset").disabled = busy || !active?.session.changed;
}

function result(message = "", invalid = []) {
  error.textContent = "";
  notice.textContent = message;
  byId("invalid").hidden = !invalid.length;
  byId("invalid").open = invalid.length > 0 && invalid.length <= 12;
  byId("invalid-rows").textContent = invalid.length ? "Current sheet rows " + invalid.join(", ") : "";
}

function showError(message) {
  error.textContent = message;
  error.scrollIntoView({ block: "nearest" });
}

function confirmAction(title, text, button, options) {
  const dialog = byId("confirm");
  byId("confirm-heading").textContent = title;
  byId("confirm-text").textContent = text;
  byId("proceed").textContent = button;
  byId("book-choice").hidden = !options;
  if (options) fillSheets(byId("initial-sheet"), options, 0);
  dialog.returnValue = "cancel";
  return new Promise(resolve => {
    // Handle each answer immediately so fast, successive dialogs cannot
    // accidentally receive an older dialog's queued close event.
    const form = dialog.querySelector("form");
    const finish = answer => {
      form.onsubmit = null;
      dialog.oncancel = null;
      dialog.close();
      resolve(answer);
    };
    form.onsubmit = event => {
      event.preventDefault();
      finish(event.submitter?.value === "yes");
    };
    dialog.oncancel = event => {
      event.preventDefault();
      finish(false);
    };
    dialog.showModal();
  });
}

// Paint the loading message before starting synchronous library work.
async function task(message, work) {
  if (busy) return;
  busy = true;
  const focus = document.activeElement;
  error.textContent = "";
  byId("busy").textContent = message;
  byId("busy").hidden = false;
  updateButtons();
  await new Promise(resolve => setTimeout(resolve, 35));
  try {
    await work();
  } catch (problem) {
    showError(problem.message || "This operation failed. Try a smaller file or a fresh export.");
  } finally {
    busy = false;
    byId("busy").hidden = true;
    updateButtons();
    if (focus && focus !== document.body && focus.getClientRects().length && !focus.disabled) {
      focus.focus({ preventScroll: true });
    } else if (focus?.id === "sample" || focus?.id === "remove") {
      chooseButton.focus({ preventScroll: true });
    }
  }
}

function fillSheets(select, names, index) {
  select.replaceChildren(...names.map((name, i) => new Option(name, String(i))));
  select.value = String(index);
}

function renderFile() {
  const hasFile = !!active;
  dropZone.classList.toggle("selected", hasFile);
  byId("start").classList.toggle("editing", hasFile);
  byId("welcome").hidden = byId("example-card").hidden = byId("help").hidden = hasFile;
  byId("workspace").hidden = !hasFile;
  byId("intro").hidden = hasFile;
  byId("selection").hidden = byId("summary").hidden = byId("remove").hidden = !hasFile;
  byId("choose-text").textContent = hasFile ? "Change file" : "Choose file";
  byId("filename").textContent = active?.name || "";
  byId("file-info").textContent = active?.info || "";
  byId("warning").textContent = active?.warnings.join(" ") || "";
  const multiple = active?.sheets.length > 1;
  byId("sheet-name").hidden = multiple;
  byId("sheet-name").textContent = active?.sheets[active.index] || "";
  sheetSelect.parentElement.hidden = !multiple;
  fillSheets(sheetSelect, active?.sheets || [], active?.index || 0);
  updateButtons();
}

// The only place that writes table cells. Treat all user values as literal text.
function previewCell(row, tag, text, scope) {
  const node = document.createElement(tag);
  if (scope) node.scope = scope;
  node.textContent = text;
  row.append(node);
  return node;
}

function renderTable(keepPosition = false) {
  const table = active?.session.table;
  const left = keepPosition ? grid.scrollLeft : 0;
  const top = keepPosition ? grid.scrollTop : 0;
  grid.hidden = byId("preview-count").hidden = !table;
  byId("rows").textContent = table ? core.number(table.rows.length) : "";
  byId("columns").textContent = table ? String(table.headers.length) : "";
  grid.replaceChildren();
  if (!table) {
    byId("preview-count").textContent = "";
    return;
  }

  const view = document.createElement("table");
  view.setAttribute("aria-label", "First 100 data rows of the current sheet");
  const header = view.createTHead().insertRow();
  previewCell(header, "th", "#", "col").setAttribute("aria-label", "Sheet row");
  table.headers.forEach((name, c) => {
    const cell = previewCell(header, "th", name, "col");
    if (name === "") {
      cell.className = "blank";
      cell.textContent = "Blank " + (c + 1);
      cell.setAttribute("aria-label", "Unnamed column " + (c + 1));
    }
  });
  const body = view.createTBody();
  const visible = table.rows.slice(0, 100);
  visible.forEach((row, r) => {
    const line = body.insertRow();
    previewCell(line, "th", String(r + 2), "row");
    for (const value of row) previewCell(line, "td", value);
  });
  grid.append(view);
  grid.scrollLeft = left;
  grid.scrollTop = top;
  byId("preview-count").textContent = "Showing " + visible.length + " of " +
    core.count(table.rows.length, "row") + " · Row 1 contains headers";
}

function setTable(file, parsed) {
  active = { ...file, session: core.session(parsed.table), warnings: parsed.warnings };
  renderFile();
  renderTable();
  result(file.demo
    ? "Sample loaded. Try Quick clean to go from 8 rows to 6. Undo brings them back."
    : "Loaded " + core.count(parsed.table.rows.length, "row") + ". Choose a cleaning tool or download a copy.");
}

async function loadFile(file, demo) {
  let bytes;
  try {
    bytes = new Uint8Array(await file.arrayBuffer());
  } catch {
    throw new Error("Could not read the file. Save it on your device and choose it again.");
  }
  const type = fileType(file);
  const candidate = { demo, name: file.name, info: type + " · " + readableSize(file.size), index: 0 };
  let parsed;
  if (type === "CSV") {
    parsed = core.readCsv(bytes);
    candidate.sheets = ["CSV"];
    candidate.info += " · " + ({ ",": "Comma", ";": "Semicolon", "\t": "Tab" })[parsed.delimiter] + " separated";
  } else {
    candidate.sheets = core.sheetNames(bytes);
    candidate.bytes = bytes;
    if (candidate.sheets.length > 1) {
      const confirmed = await confirmAction("Choose a sheet", "CleanSheet opens one sheet at a time. Switching sheets discards your changes.",
        "Open sheet", candidate.sheets);
      if (!confirmed) return;
      candidate.index = Number(byId("initial-sheet").value);
    }
    parsed = core.readSheet(bytes, candidate.index);
  }
  if (active?.session.changed && !await confirmAction("Replace file?",
      "You will lose changes to the current sheet. Download a copy first if you want to keep them.", "Replace file")) return;
  setTable(candidate, parsed);
}

function selectFiles(files, demo = false) {
  if (busy || document.querySelector("dialog[open]")) return;
  const problem = selectionError(files);
  if (problem) return showError(problem + (active ? " The current sheet is unchanged." : ""));
  // Capture File immediately. A dropped FileList is valid only during its event.
  const candidate = files[0];
  task("Reading spreadsheet…", async () => {
    try { await loadFile(candidate, demo); }
    catch (problem) { showError(problem.message + (active ? " The current sheet is unchanged." : "")); }
  });
}

async function switchSheet() {
  const index = Number(sheetSelect.value);
  sheetSelect.value = String(active.index);
  if (index === active.index) return;
  if (!await confirmAction("Switch sheets?", "Switching sheets discards changes to this sheet. Download a copy first to keep them.", "Switch sheet")) return;
  task("Opening sheet…", () => {
    const parsed = core.readSheet(active.bytes, index);
    setTable({ ...active, index }, parsed);
  });
}

async function removeFile() {
  if (active.session.changed && !await confirmAction("Remove file?", "Changes to this sheet will be lost.", "Remove file")) return;
  active = null;
  byId("date-list").replaceChildren();
  byId("initial-sheet").replaceChildren();
  byId("example").textContent = "";
  byId("day-label").textContent = "";
  byId("month-label").textContent = "";
  renderFile();
  renderTable();
  result();
  chooseButton.focus();
}

function clean(action, ...options) {
  task("Cleaning spreadsheet…", () => {
    const state = active.session;
    const outcome = core[action](state.table, ...options);
    state.apply(outcome);
    if (outcome.changed) renderTable(true);
    result(outcome.message, outcome.invalid);
    notice.scrollIntoView({ block: "nearest" });
  });
}

function dateColumns() {
  return Array.from(byId("date-list").querySelectorAll("input:checked"), input => +input.value);
}

function updateDateForm() {
  const columns = dateColumns();
  const sample = core.ambiguousExample(active.session.table, columns);
  byId("date-order").hidden = !sample;
  if (sample) {
    byId("example").textContent = "How should we read " + sample + "?";
    byId("day-label").textContent = "Day first (" + core.previewDate(sample, "day") + ")";
    byId("month-label").textContent = "Month first (" + core.previewDate(sample, "month") + ")";
  }
  byId("apply-dates").disabled = !columns.length || (!!sample && !byId("date-form").elements.order.value);
}

function openDates() {
  byId("date-form").reset();
  const table = active.session.table;
  const labels = table.headers.map((name, index) => {
    const label = document.createElement("label");
    const input = document.createElement("input");
    input.type = "checkbox";
    input.value = index;
    const caption = document.createElement("span");
    caption.textContent = (index + 1) + ". " + (name || "Unnamed column");
    label.append(input, caption);
    return label;
  });
  byId("date-list").replaceChildren(...labels);
  updateDateForm();
  dateDialog.showModal();
}

function applyDates(event) {
  event.preventDefault();
  const columns = dateColumns();
  const order = byId("date-form").elements.order.value;
  dateDialog.close();
  clean("dates", columns, order);
}

function undo() {
  active.session.undo();
  renderTable(true);
  updateButtons();
  result("Undid the last change.");
}

async function reset() {
  if (!await confirmAction("Reset this sheet?", "Restore the original data and clear the undo history for this sheet.", "Reset sheet")) return;
  active.session.reset();
  renderTable();
  updateButtons();
  result("Restored the original sheet.");
}

function saveBlob(bytes, type, filename) {
  const url = URL.createObjectURL(new Blob([bytes], { type }));
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.append(link);
  link.click();
  link.remove();
  // Give Safari time to consume the URL before releasing the file.
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

async function download(format) {
  const excel = format === "xlsx";
  if (excel && !await confirmAction("Download XLSX?",
      "Only the current sheet is included. All cells are saved as text. Formatting, formulas and other sheets are not preserved.", "Download XLSX")) return;
  task("Preparing download…", () => {
    const table = active.session.table;
    const name = (active.name.replace(/\.(csv|xlsx)$/i, "") || "sheet") + "-cleaned." + format;
    let message = "Prepared " + name + ".";
    if (excel) {
      const bytes = core.xlsxOutput(table);
      saveBlob(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", name);
    } else {
      const { data, protectedCount } = core.csvOutput(table);
      saveBlob(data, "text/csv;charset=utf-8", name);
      if (protectedCount) message += " Added a safety apostrophe to " + core.count(protectedCount, "formula-like cell") + ".";
      message += " Use XLSX to keep leading zeros when opening in Excel.";
    }
    result(message);
    notice.scrollIntoView({ block: "nearest" });
  });
}

function trySample() {
  const sample = new File([sampleCsv], "sample-messy.csv", { type: "text/csv;charset=utf-8" });
  selectFiles([sample], true);
}

// Use the real cleaner on the bundled contacts. Never pass a visitor's
// session, file name, or current URL to the public sharing controls.
function showExample(after) {
  const source = core.readCsv(new TextEncoder().encode(sampleCsv)).table;
  const cleaned = core.quick(source);
  const table = after ? cleaned.table : source;
  const body = byId("example-body");
  body.replaceChildren();
  const seen = new Set();
  const firstSix = table.rows.slice(0, 6);
  for (const row of firstSix) {
    const line = body.insertRow();
    const key = JSON.stringify(row);
    const duplicate = seen.has(key);
    const blank = row.every(value => !value);
    seen.add(key);
    for (const value of row.slice(0, 3)) previewCell(line, "td", value);
    const label = after ? "Kept" : blank ? "Blank row" : duplicate ? "Duplicate"
      : row[1] !== row[1].trim() || / {2}/.test(row[1]) ? "Spaces" : "";
    const cell = previewCell(line, "td", "");
    if (!label) continue;
    const note = document.createElement("span");
    note.textContent = label;
    note.className = after ? "kept" : blank || duplicate ? "removed" : "trimmed";
    cell.append(note);
  }
  byId("before").setAttribute("aria-pressed", String(!after));
  byId("after").setAttribute("aria-pressed", String(after));
  byId("example-count").textContent = (after ? "After" : "Before") + " Quick clean · " +
    firstSix.length + " of " + core.count(table.rows.length, "row") + " · " +
    core.count(table.headers.length, "column");
}

let copyTimer;
async function copyDemo() {
  const url = new URL("?demo=1", document.querySelector('link[rel="canonical"]').href).href;
  const status = byId("share-status");
  clearTimeout(copyTimer);
  status.textContent = "";
  try {
    await navigator.clipboard.writeText(url);
    status.textContent = "Demo link copied. Only the sample is shared.";
    copyTimer = setTimeout(() => { status.textContent = ""; }, 3500);
  } catch {
    const field = byId("demo-url");
    field.value = url;
    byId("copy-dialog").showModal();
    field.select();
  }
}

function isFileDrag(event) {
  return Array.from(event.dataTransfer.types).includes("Files");
}

function showDropTarget(event) {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = "copy";
  dropZone.classList.add("dragging");
}

function hideDropTarget(event) {
  if (!dropZone.contains(event.relatedTarget)) dropZone.classList.remove("dragging");
}

function receiveDrop(event) {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  dropZone.classList.remove("dragging");
  selectFiles(event.dataTransfer.files);
}

// Prevent the browser from navigating away if a file misses the drop zone.
function preventFileNavigation(event) {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  if (!dropZone.contains(event.target)) {
    event.dataTransfer.dropEffect = "none";
    dropZone.classList.remove("dragging");
  }
}

setTheme(initialTheme());
themeButton.addEventListener("click", switchTheme);
chooseButton.addEventListener("click", () => picker.click());
picker.addEventListener("change", () => {
  if (picker.files.length) selectFiles(Array.from(picker.files));
  picker.value = ""; // Allow selecting the same file again.
});
byId("share").addEventListener("click", copyDemo);
byId("sample").addEventListener("click", trySample);
byId("remove").addEventListener("click", removeFile);
dropZone.addEventListener("dragenter", showDropTarget);
dropZone.addEventListener("dragover", showDropTarget);
dropZone.addEventListener("dragleave", hideDropTarget);
dropZone.addEventListener("drop", receiveDrop);
window.addEventListener("dragover", preventFileNavigation);
window.addEventListener("drop", preventFileNavigation);
sheetSelect.addEventListener("change", switchSheet);
for (const action of actions) {
  byId(action).addEventListener("click", action === "dates" ? openDates : () => clean(action));
}
byId("date-form").addEventListener("change", updateDateForm);
byId("date-form").addEventListener("submit", applyDates);
byId("cancel-dates").addEventListener("click", () => dateDialog.close());
byId("undo").addEventListener("click", undo);
byId("reset").addEventListener("click", reset);
byId("csv").addEventListener("click", () => download("csv"));
byId("xlsx").addEventListener("click", () => download("xlsx"));

if (!core || !window.Papa || !window.XLSX) {
  showError("A file reader could not load. Reload the page or unzip the entire project, including the vendor folder.");
  if (!core) {
    byId("sample").disabled = chooseButton.disabled = true;
    dropZone.removeEventListener("drop", receiveDrop);
  }
}

if (core && window.Papa) {
  showExample(false);
  byId("before").addEventListener("click", () => showExample(false));
  byId("after").addEventListener("click", () => showExample(true));
  if (new URLSearchParams(location.search).get("demo") === "1") trySample();
} else {
  byId("before").disabled = byId("after").disabled = true;
  byId("example-count").textContent = "The sample needs the CSV reader.";
}
