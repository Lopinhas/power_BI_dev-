const state = {
  sheets: {},
  bmpPrices: {},
  currentSheet: null,
  filteredRows: [],
  editingRowId: null,
  chart1: null,
  chart2: null
};

const fileInput = document.getElementById("fileInput");
const sheetSelect = document.getElementById("sheetSelect");
const yearFilter = document.getElementById("yearFilter");
const monthFilter = document.getElementById("monthFilter");
const searchInput = document.getElementById("searchInput");
const onlyAlertsCheck = document.getElementById("onlyAlertsCheck");
const exportCsvBtn = document.getElementById("exportCsvBtn");
const statusText = document.getElementById("statusText");

const chart1Mode = document.getElementById("chart1Mode");
const chart1Scale = document.getElementById("chart1Scale");
const chart2Mode = document.getElementById("chart2Mode");
const chart2Scale = document.getElementById("chart2Scale");

const divModal = document.getElementById("divModal");
const closeModalBtn = document.getElementById("closeModalBtn");
const divForm = document.getElementById("divForm");
const divTypeSelect = document.getElementById("divTypeSelect");
const customDivBox = document.getElementById("customDivBox");
const customDivInput = document.getElementById("customDivInput");
const divObsInput = document.getElementById("divObsInput");
const clearDivBtn = document.getElementById("clearDivBtn");
const divModalContext = document.getElementById("divModalContext");

fileInput.addEventListener("change", handleFileUpload);
sheetSelect.addEventListener("change", () => {
  populateDateFilters(sheetSelect.value);
  renderDashboard();
});
yearFilter.addEventListener("change", () => {
  populateMonthFilter(sheetSelect.value, yearFilter.value);
  renderDashboard();
});
monthFilter.addEventListener("change", renderDashboard);
searchInput.addEventListener("input", renderDashboard);
onlyAlertsCheck.addEventListener("change", renderDashboard);
exportCsvBtn.addEventListener("click", exportFilteredCsv);

chart1Mode.addEventListener("change", renderDashboard);
chart1Scale.addEventListener("change", renderDashboard);
chart2Mode.addEventListener("change", renderDashboard);
chart2Scale.addEventListener("change", renderDashboard);

closeModalBtn.addEventListener("click", closeDivModal);
divModal.addEventListener("click", (e) => {
  if (e.target === divModal) closeDivModal();
});
divTypeSelect.addEventListener("change", () => {
  customDivBox.classList.toggle("hidden", divTypeSelect.value !== "OUTRA");
});
divForm.addEventListener("submit", handleSaveDiv);
clearDivBtn.addEventListener("click", handleClearDiv);

function handleFileUpload(event) {
  const file = event.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array", cellDates: true });

    state.sheets = {};
    state.bmpPrices = {};

    workbook.SheetNames.forEach((name) => {
      const sheet = workbook.Sheets[name];
      state.sheets[name] = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    });

    if (state.sheets["BMP"]) {
      state.sheets["BMP"].forEach((row) => {
        const cod = normalizeText(row["Cód EBF"]);
        const price = parseNumber(row["VL UNIT"]);
        if (cod && price > 0 && !state.bmpPrices[cod]) {
          state.bmpPrices[cod] = price;
        }
      });
    }

    workbook.SheetNames.forEach((name) => {
      state.sheets[name] = enrichRows(name, state.sheets[name]);
    });

    sheetSelect.innerHTML = "";
    workbook.SheetNames.forEach((name) => {
      const opt = document.createElement("option");
      opt.value = name;
      opt.textContent = `${name} (${state.sheets[name].length})`;
      sheetSelect.appendChild(opt);
    });

    sheetSelect.disabled = false;
    yearFilter.disabled = false;
    monthFilter.disabled = false;
    searchInput.disabled = false;
    onlyAlertsCheck.disabled = false;
    exportCsvBtn.disabled = false;

    document.getElementById("kpiSheets").textContent = workbook.SheetNames.length;
    statusText.textContent = `${file.name} • ${workbook.SheetNames.length} abas carregadas`;

    const initialSheet = workbook.SheetNames.includes("EBF") ? "EBF" : workbook.SheetNames[0];
    sheetSelect.value = initialSheet;
    populateDateFilters(initialSheet);
    renderDashboard();
  };

  reader.readAsArrayBuffer(file);
}

function normalizeText(val) {
  if (val === null || val === undefined) return "";
  return String(val).trim().replace(/\s+/g, " ").toUpperCase();
}

function parseNumber(val) {
  if (typeof val === "number") return Number.isFinite(val) ? val : 0;
  if (!val) return 0;
  let str = String(val).trim();
  if (str.includes(",") && str.includes(".")) {
    str = str.replace(/\./g, "").replace(",", ".");
  } else if (str.includes(",")) {
    str = str.replace(",", ".");
  }
  const num = parseFloat(str.replace(/[^\d.-]/g, ""));
  return Number.isFinite(num) ? num : 0;
}

function extractYearMonth(val) {
  if (!val) return { year: null, month: null, ym: "SEM_DATA" };

  if (val instanceof Date && !isNaN(val)) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, "0");
    return { year: y, month: m, ym: `${y}-${m}` };
  }

  const str = String(val).trim
