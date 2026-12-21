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

const maxBytes = 10_000_000;
const themeKey = "cleansheet-theme";
const byId = id => document.getElementById(id);
const picker = byId("picker");
const dropZone = byId("drop-zone");
const chooseButton = byId("choose");
const themeButton = byId("theme");
const notice = byId("notice");
const error = byId("error");

let selectedFile = null;
let selectionNumber = 0;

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
  if (file.size > maxBytes) return "This file is too large. Choose a file of 10 MB or less.";
  return "";
}

// Check a small slice for obvious mistakes without parsing any rows or
// loading a whole workbook into memory. Full format checks belong to parsing.
async function checkFileStart(file) {
  const bytes = new Uint8Array(await file.slice(0, 4096).arrayBuffer());
  if (fileType(file) === "XLSX") {
    const binaryOffice = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
    if (binaryOffice.every((byte, i) => bytes[i] === byte)) {
      return "This may be a protected or older workbook. Save an unprotected .xlsx copy and try again.";
    }
    // XLSX files are ZIP containers. The first four bytes mark a file entry.
    if (![0x50, 0x4b, 0x03, 0x04].every((byte, i) => bytes[i] === byte)) {
      return "This does not look like an XLSX workbook. Save a new .xlsx copy in Excel and try again.";
    }
  } else {
    if (bytes.includes(0)) return "This file may be binary or UTF-16. Export it as a UTF-8 CSV and try again.";
    if (bytes.length === file.size && !new TextDecoder().decode(bytes).trim()) {
      return "This CSV looks blank. Choose a file that contains data.";
    }
  }
  return "";
}

function showSelection() {
  const hasFile = selectedFile !== null;
  dropZone.classList.toggle("selected", hasFile);
  byId("intro").hidden = hasFile;
  byId("selection").hidden = !hasFile;
  byId("remove").hidden = !hasFile;
  byId("choose-text").textContent = hasFile ? "Change file" : "Choose file";

  // textContent shows file names literally, even if they contain HTML tags.
  byId("filename").textContent = hasFile ? selectedFile.name : "";
  byId("file-info").textContent = hasFile
    ? fileType(selectedFile) + " · " + readableSize(selectedFile.size)
    : "";
  byId("preview-title").textContent = hasFile ? "File selected" : "No data to preview";
  byId("preview-note").textContent = hasFile
    ? "This version checks the file type and size. Preview, cleaning and downloads are still in development."
    : "Choose a file or try the sample data.";
}

function showError(message) {
  notice.textContent = "";
  error.textContent = message + (selectedFile ? " Your previous file is still selected." : "");
}

async function selectFiles(files) {
  // A second selection or Remove must win even if an earlier read finishes last.
  const request = ++selectionNumber;
  error.textContent = "";
  const problem = selectionError(files);
  if (problem) return showError(problem);

  const candidate = files[0];
  notice.textContent = "Checking file…";
  let issue;
  try {
    issue = await checkFileStart(candidate);
  } catch {
    issue = "Could not read this file. Check that it is saved on this device, then choose it again.";
  }
  if (request !== selectionNumber) return;
  if (issue) return showError(issue);

  selectedFile = candidate;
  showSelection();
  notice.textContent = "";
  byId("announcement").textContent = candidate.name + " selected. File type and size checked.";
  if (fileType(candidate) === "XLSX") {
    notice.textContent = "Long numbers already rounded by Excel cannot be recovered.";
  }
  if (document.activeElement === byId("sample") || document.activeElement === document.body) {
    chooseButton.focus({ preventScroll: true });
  }
}

function removeFile() {
  ++selectionNumber;
  selectedFile = null;
  error.textContent = "";
  notice.textContent = "";
  showSelection();
  byId("announcement").textContent = "File removed.";
  chooseButton.focus();
}

function trySample() {
  const sample = new File([sampleCsv], "sample-messy.csv", { type: "text/csv;charset=utf-8" });
  selectFiles([sample]);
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
byId("sample").addEventListener("click", trySample);
byId("remove").addEventListener("click", removeFile);
dropZone.addEventListener("dragenter", showDropTarget);
dropZone.addEventListener("dragover", showDropTarget);
dropZone.addEventListener("dragleave", hideDropTarget);
dropZone.addEventListener("drop", receiveDrop);
window.addEventListener("dragover", preventFileNavigation);
window.addEventListener("drop", preventFileNavigation);
