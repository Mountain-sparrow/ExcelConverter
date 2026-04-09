const state = {
  sessionId: null,
  workbook: null,
  activeSheetIndex: 0,
  dirty: false
};

const elements = {
  uploadForm: document.querySelector("#upload-form"),
  fileInput: document.querySelector("#file-input"),
  uploadButton: document.querySelector("#upload-button"),
  saveButton: document.querySelector("#save-button"),
  exportButton: document.querySelector("#export-button"),
  addRowButton: document.querySelector("#add-row-button"),
  addColumnButton: document.querySelector("#add-column-button"),
  statusMessage: document.querySelector("#status-message"),
  summaryGrid: document.querySelector("#summary-grid"),
  notesList: document.querySelector("#notes-list"),
  sheetTabs: document.querySelector("#sheet-tabs"),
  gridWrapper: document.querySelector("#grid-wrapper")
};

elements.uploadForm.addEventListener("submit", handleUpload);
elements.saveButton.addEventListener("click", saveWorkbook);
elements.exportButton.addEventListener("click", exportWorkbook);
elements.addRowButton.addEventListener("click", addRow);
elements.addColumnButton.addEventListener("click", addColumn);

async function handleUpload(event) {
  event.preventDefault();
  const file = elements.fileInput.files?.[0];
  if (!file) {
    setStatus("Select a file before converting.", "error");
    return;
  }

  const formData = new FormData();
  formData.append("file", file);

  setBusy(true);
  setStatus(`Converting ${file.name}...`);

  try {
    const response = await fetch("/api/upload", {
      method: "POST",
      body: formData
    });
    const payload = await response.json();
    if (!response.ok) {
      throw new Error(payload.detail || "Upload failed.");
    }

    state.sessionId = payload.session_id;
    state.workbook = payload;
    state.activeSheetIndex = 0;
    state.dirty = false;

    render();
    setStatus("Conversion finished. Review the grid and export when ready.", "success");
  } catch (error) {
    setStatus(error.message || "Upload failed.", "error");
  } finally {
    setBusy(false);
  }
}

async function saveWorkbook() {
  if (!state.sessionId || !state.workbook) {
    return;
  }

  setBusy(true);
  setStatus("Saving workbook edits...");
  try {
    const response = await fetch(`/api/session/${state.sessionId}`, {
      method: "PUT",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        sheets: state.workbook.sheets,
        notes: state.workbook.notes
      })
    });
    const payload = await response.json();
    if (!response.ok) {
      throw new Error(payload.detail || "Save failed.");
    }
    state.workbook = payload;
    state.dirty = false;
    render();
    setStatus("Workbook changes saved.", "success");
  } catch (error) {
    setStatus(error.message || "Save failed.", "error");
  } finally {
    setBusy(false);
  }
}

async function exportWorkbook() {
  if (!state.sessionId || !state.workbook) {
    return;
  }

  setBusy(true);
  setStatus("Preparing Excel export...");
  try {
    const response = await fetch(`/api/export/${state.sessionId}`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        sheets: state.workbook.sheets
      })
    });

    if (!response.ok) {
      const payload = await response.json();
      throw new Error(payload.detail || "Export failed.");
    }

    const blob = await response.blob();
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = `${stripExtension(state.workbook.source_name || "converted")}.xlsx`;
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    URL.revokeObjectURL(url);
    state.dirty = false;
    render();
    setStatus("Excel file downloaded.", "success");
  } catch (error) {
    setStatus(error.message || "Export failed.", "error");
  } finally {
    setBusy(false);
  }
}

function addRow() {
  const sheet = getActiveSheet();
  if (!sheet) {
    return;
  }
  sheet.rows.push(new Array(sheet.headers.length).fill(""));
  syncSheetMetrics(sheet);
  markDirty();
}

function addColumn() {
  const sheet = getActiveSheet();
  if (!sheet) {
    return;
  }
  sheet.headers.push(`Column ${sheet.headers.length + 1}`);
  sheet.rows = sheet.rows.map((row) => [...row, ""]);
  syncSheetMetrics(sheet);
  markDirty();
}

function updateHeader(columnIndex, value) {
  const sheet = getActiveSheet();
  if (!sheet) {
    return;
  }
  sheet.headers[columnIndex] = value;
  syncSheetMetrics(sheet);
  markDirty(false);
}

function updateCell(rowIndex, columnIndex, value) {
  const sheet = getActiveSheet();
  if (!sheet) {
    return;
  }
  if (!sheet.rows[rowIndex]) {
    sheet.rows[rowIndex] = new Array(sheet.headers.length).fill("");
  }
  sheet.rows[rowIndex][columnIndex] = value;
  syncSheetMetrics(sheet);
  markDirty(false);
}

function markDirty(shouldRender = true) {
  state.dirty = true;
  if (shouldRender) {
    render();
  } else {
    syncButtons();
  }
}

function render() {
  renderSummary();
  renderNotes();
  renderTabs();
  renderGrid();
  syncButtons();
}

function renderSummary() {
  const workbook = state.workbook;
  const summaryItems = workbook
    ? [
        ["Source", workbook.source_name],
        ["Mode", workbook.extraction_mode],
        ["Sheets", String(workbook.sheets.length)],
        ["OCR", workbook.ocr_available ? "Available" : "Unavailable"]
      ]
    : [
        ["Source", "None"],
        ["Mode", "Waiting"],
        ["Sheets", "0"],
        ["OCR", "Unknown"]
      ];

  elements.summaryGrid.innerHTML = "";
  summaryItems.forEach(([label, value]) => {
    const item = document.createElement("div");
    item.innerHTML = `<dt>${label}</dt><dd>${value}</dd>`;
    elements.summaryGrid.appendChild(item);
  });
}

function renderNotes() {
  const notes = state.workbook?.notes || [];
  elements.notesList.innerHTML = "";

  if (!notes.length) {
    const item = document.createElement("li");
    item.textContent = "No conversion notes yet.";
    elements.notesList.appendChild(item);
    return;
  }

  notes.forEach((note) => {
    const item = document.createElement("li");
    item.textContent = note;
    elements.notesList.appendChild(item);
  });
}

function renderTabs() {
  const workbook = state.workbook;
  elements.sheetTabs.innerHTML = "";

  if (!workbook) {
    return;
  }

  workbook.sheets.forEach((sheet, index) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = `sheet-tab${index === state.activeSheetIndex ? " active" : ""}`;
    button.textContent = `${sheet.name} · ${sheet.row_count || sheet.rows.length} rows`;
    button.addEventListener("click", () => {
      state.activeSheetIndex = index;
      render();
    });
    elements.sheetTabs.appendChild(button);
  });
}

function renderGrid() {
  const sheet = getActiveSheet();
  if (!sheet) {
    elements.gridWrapper.innerHTML = `
      <div class="empty-state">
        <h3>No sheet loaded</h3>
        <p>The extracted grid will appear here after upload.</p>
      </div>
    `;
    return;
  }

  const table = document.createElement("table");
  table.className = "grid-table";

  const thead = document.createElement("thead");
  const headerRow = document.createElement("tr");
  const indexHeader = document.createElement("th");
  indexHeader.className = "row-index";
  indexHeader.textContent = "#";
  headerRow.appendChild(indexHeader);

  sheet.headers.forEach((header, columnIndex) => {
    const cell = document.createElement("th");
    const input = document.createElement("textarea");
    input.className = "header-input";
    input.value = header;
    input.rows = 2;
    input.addEventListener("change", (event) => {
      updateHeader(columnIndex, event.target.value);
    });
    cell.appendChild(input);
    headerRow.appendChild(cell);
  });

  thead.appendChild(headerRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  sheet.rows.forEach((row, rowIndex) => {
    const tableRow = document.createElement("tr");
    const rowIndexCell = document.createElement("th");
    rowIndexCell.className = "row-index";
    rowIndexCell.textContent = String(rowIndex + 1);
    tableRow.appendChild(rowIndexCell);

    sheet.headers.forEach((_, columnIndex) => {
      const cell = document.createElement("td");
      const input = document.createElement("textarea");
      input.className = "cell-input";
      input.rows = 2;
      input.value = row[columnIndex] || "";
      input.addEventListener("change", (event) => {
        updateCell(rowIndex, columnIndex, event.target.value);
      });
      cell.appendChild(input);
      tableRow.appendChild(cell);
    });

    tbody.appendChild(tableRow);
  });

  table.appendChild(tbody);
  elements.gridWrapper.innerHTML = "";
  elements.gridWrapper.appendChild(table);
}

function syncButtons() {
  const hasWorkbook = Boolean(state.workbook && state.sessionId);
  elements.saveButton.disabled = !hasWorkbook || !state.dirty;
  elements.exportButton.disabled = !hasWorkbook;
  elements.addRowButton.disabled = !hasWorkbook;
  elements.addColumnButton.disabled = !hasWorkbook;
}

function setBusy(isBusy) {
  elements.uploadButton.disabled = isBusy;
  if (isBusy) {
    elements.saveButton.disabled = true;
    elements.exportButton.disabled = true;
    elements.addRowButton.disabled = true;
    elements.addColumnButton.disabled = true;
  } else {
    syncButtons();
  }
}

function setStatus(message, tone = "") {
  elements.statusMessage.textContent = message;
  elements.statusMessage.className = `status-message${tone ? ` ${tone}` : ""}`;
}

function getActiveSheet() {
  return state.workbook?.sheets?.[state.activeSheetIndex] || null;
}

function syncSheetMetrics(sheet) {
  sheet.row_count = sheet.rows.length;
  sheet.column_count = sheet.headers.length;
}

function stripExtension(filename) {
  return filename.replace(/\.[^/.]+$/, "");
}
