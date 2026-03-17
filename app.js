const WORKBOOK_PATH = "./Economic_Convergence_Analysis.xlsx";
const PAGE_SIZE = 30;

const state = {
  workbook: null,
  sheets: [],
  activeSheet: null,
  headers: [],
  rows: [],
  filteredRows: [],
  query: "",
  sort: { index: null, direction: "asc" },
  page: 1,
};

const refs = {
  tabs: document.getElementById("sheetTabs"),
  sheetTitle: document.getElementById("sheetTitle"),
  sheetSubtitle: document.getElementById("sheetSubtitle"),
  globalSearch: document.getElementById("globalSearch"),
  status: document.getElementById("statusMessage"),
  totalRows: document.getElementById("totalRows"),
  visibleRows: document.getElementById("visibleRows"),
  sheetRows: document.getElementById("sheetRows"),
  columnCount: document.getElementById("columnCount"),
  tableHead: document.querySelector("#dataTable thead"),
  tableBody: document.querySelector("#dataTable tbody"),
  pager: document.getElementById("pager"),
  exportCsvBtn: document.getElementById("exportCsvBtn"),
  resetFiltersBtn: document.getElementById("resetFiltersBtn"),
};

function formatNumber(value) {
  if (typeof value === "number") {
    return Intl.NumberFormat("en-US", { maximumFractionDigits: 2 }).format(value);
  }
  return value ?? "";
}

function looksNumeric(value) {
  return typeof value === "number" || /^-?\d+(\.\d+)?$/.test(String(value).trim());
}

function parseNumeric(value) {
  if (typeof value === "number") return value;
  const clean = String(value).replace(/,/g, "").trim();
  const parsed = Number(clean);
  return Number.isFinite(parsed) ? parsed : null;
}

function setStatus(message, isError = false) {
  refs.status.textContent = message;
  refs.status.style.color = isError ? "#f15b66" : "#8fa5c8";
}

function createTabs() {
  refs.tabs.innerHTML = "";
  state.sheets.forEach((sheetName) => {
    const btn = document.createElement("button");
    btn.className = `tab-btn ${sheetName === state.activeSheet ? "active" : ""}`;
    btn.type = "button";
    btn.textContent = sheetName;
    btn.addEventListener("click", () => {
      if (state.activeSheet === sheetName) return;
      state.activeSheet = sheetName;
      state.query = "";
      state.sort = { index: null, direction: "asc" };
      state.page = 1;
      refs.globalSearch.value = "";
      loadSheet(sheetName);
      createTabs();
    });
    refs.tabs.appendChild(btn);
  });
}

function resolveSheetData(sheetName) {
  const ws = state.workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(ws, {
    header: 1,
    raw: false,
    blankrows: false,
    defval: "",
  });

  const meaningful = rows.filter((row) => row.some((cell) => String(cell).trim() !== ""));
  if (!meaningful.length) return { headers: [], data: [] };

  const headerRowIndex = meaningful.findIndex(
    (row) => row.filter((cell) => String(cell).trim() !== "").length >= 3
  );

  const start = headerRowIndex >= 0 ? headerRowIndex : 0;
  const headerCandidate = meaningful[start] || [];
  const headers = headerCandidate.map((h, i) => (String(h).trim() || `Column ${i + 1}`));

  const dataRows = meaningful.slice(start + 1).map((row) => {
    const obj = {};
    headers.forEach((header, i) => {
      obj[header] = row[i] ?? "";
    });
    return obj;
  });

  return { headers, data: dataRows };
}

function applySearchAndSort() {
  const query = state.query.trim().toLowerCase();

  let rows = state.rows;
  if (query) {
    rows = rows.filter((row) =>
      state.headers.some((header) => String(row[header] ?? "").toLowerCase().includes(query))
    );
  }

  if (state.sort.index !== null) {
    const { index, direction } = state.sort;
    const key = state.headers[index];

    rows = [...rows].sort((a, b) => {
      const av = a[key] ?? "";
      const bv = b[key] ?? "";

      if (looksNumeric(av) && looksNumeric(bv)) {
        const an = parseNumeric(av) ?? 0;
        const bn = parseNumeric(bv) ?? 0;
        return direction === "asc" ? an - bn : bn - an;
      }

      const cmp = String(av).localeCompare(String(bv), undefined, {
        numeric: true,
        sensitivity: "base",
      });
      return direction === "asc" ? cmp : -cmp;
    });
  }

  state.filteredRows = rows;
}

function buildHeader() {
  refs.tableHead.innerHTML = "";
  const tr = document.createElement("tr");

  state.headers.forEach((header, index) => {
    const th = document.createElement("th");
    th.textContent = header;

    if (state.sort.index === index) {
      th.classList.add(state.sort.direction === "asc" ? "sort-asc" : "sort-desc");
    }

    th.addEventListener("click", () => {
      if (state.sort.index === index) {
        state.sort.direction = state.sort.direction === "asc" ? "desc" : "asc";
      } else {
        state.sort = { index, direction: "asc" };
      }
      state.page = 1;
      applySearchAndSort();
      render();
    });

    tr.appendChild(th);
  });

  refs.tableHead.appendChild(tr);
}

function buildBody() {
  refs.tableBody.innerHTML = "";

  const start = (state.page - 1) * PAGE_SIZE;
  const pageRows = state.filteredRows.slice(start, start + PAGE_SIZE);

  const frag = document.createDocumentFragment();
  pageRows.forEach((row) => {
    const tr = document.createElement("tr");

    state.headers.forEach((header) => {
      const td = document.createElement("td");
      const raw = row[header];
      const numeric = parseNumeric(raw);

      td.textContent = formatNumber(raw);

      if (numeric !== null && numeric > 0 && String(raw).includes("-")) {
        td.classList.add("value-neg");
      } else if (numeric !== null && numeric > 0 && /^\+?\d/.test(String(raw))) {
        td.classList.add("value-pos");
      } else if (numeric !== null && numeric < 0) {
        td.classList.add("value-neg");
      }

      tr.appendChild(td);
    });

    frag.appendChild(tr);
  });

  refs.tableBody.appendChild(frag);
}

function buildPager() {
  const totalPages = Math.max(1, Math.ceil(state.filteredRows.length / PAGE_SIZE));
  if (state.page > totalPages) state.page = totalPages;

  refs.pager.innerHTML = "";

  const info = document.createElement("div");
  const from = state.filteredRows.length === 0 ? 0 : (state.page - 1) * PAGE_SIZE + 1;
  const to = Math.min(state.page * PAGE_SIZE, state.filteredRows.length);
  info.textContent = `Showing ${from}-${to} of ${state.filteredRows.length}`;

  const controls = document.createElement("div");
  controls.className = "pager-controls";

  const prev = document.createElement("button");
  prev.className = "pager-btn";
  prev.type = "button";
  prev.textContent = "Previous";
  prev.disabled = state.page <= 1;
  prev.addEventListener("click", () => {
    state.page -= 1;
    render();
  });

  const current = document.createElement("span");
  current.textContent = `Page ${state.page} / ${totalPages}`;

  const next = document.createElement("button");
  next.className = "pager-btn";
  next.type = "button";
  next.textContent = "Next";
  next.disabled = state.page >= totalPages;
  next.addEventListener("click", () => {
    state.page += 1;
    render();
  });

  controls.append(prev, current, next);
  refs.pager.append(info, controls);
}

function updateKpis() {
  refs.visibleRows.textContent = Intl.NumberFormat("en-US").format(state.filteredRows.length);
  refs.sheetRows.textContent = Intl.NumberFormat("en-US").format(state.rows.length);
  refs.columnCount.textContent = String(state.headers.length);
  refs.totalRows.textContent = `${Intl.NumberFormat("en-US").format(state.filteredRows.length)} rows`;
}

function render() {
  buildHeader();
  buildBody();
  buildPager();
  updateKpis();

  refs.sheetTitle.textContent = `${state.activeSheet} Datasheet`;
  refs.sheetSubtitle.textContent = `Source: Economic_Convergence_Analysis.xlsx`;

  if (!state.filteredRows.length) {
    setStatus("No rows match your current search.");
  } else {
    setStatus("Click any column header to sort. Search updates instantly across all columns.");
  }
}

function loadSheet(sheetName) {
  const { headers, data } = resolveSheetData(sheetName);
  state.headers = headers;
  state.rows = data;
  applySearchAndSort();
  render();
}

function exportCurrentViewToCsv() {
  const rowsToExport = state.filteredRows;
  if (!rowsToExport.length) {
    setStatus("No rows to export.", true);
    return;
  }

  const ws = XLSX.utils.json_to_sheet(rowsToExport, { header: state.headers });
  const csv = XLSX.utils.sheet_to_csv(ws);
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });

  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `${state.activeSheet.replace(/\s+/g, "_")}_filtered.csv`;
  a.click();
  URL.revokeObjectURL(url);
}

function bindEvents() {
  refs.globalSearch.addEventListener("input", (event) => {
    state.query = event.target.value;
    state.page = 1;
    applySearchAndSort();
    render();
  });

  refs.exportCsvBtn.addEventListener("click", exportCurrentViewToCsv);

  refs.resetFiltersBtn.addEventListener("click", () => {
    state.query = "";
    state.sort = { index: null, direction: "asc" };
    state.page = 1;
    refs.globalSearch.value = "";
    applySearchAndSort();
    render();
  });
}

async function init() {
  bindEvents();

  try {
    const response = await fetch(WORKBOOK_PATH);
    if (!response.ok) {
      throw new Error(`Failed to load workbook (${response.status})`);
    }

    const arrayBuffer = await response.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    state.workbook = workbook;
    state.sheets = workbook.SheetNames.filter((name) => name !== "Dashboard");
    state.activeSheet = state.sheets[0] || workbook.SheetNames[0];

    if (!state.activeSheet) {
      throw new Error("Workbook contains no sheets.");
    }

    createTabs();
    loadSheet(state.activeSheet);
  } catch (error) {
    console.error(error);
    setStatus(`Unable to initialize workbook: ${error.message}`, true);
    refs.sheetTitle.textContent = "Unable to load workbook";
    refs.sheetSubtitle.textContent = "Verify the workbook file is present and readable.";
  }
}

init();
