const state = {
  sheets: {},
  bmpPrices: {},
  currentSheet: null,
  filteredRows: [],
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
    statusText.textContent = `Planilha importada: ${file.name} (${workbook.SheetNames.length} abas)`;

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

  const str = String(val).trim();

  // Formato ISO ou AAAA-MM-DD
  const isoMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    const y = parseInt(isoMatch[1], 10);
    const m = String(parseInt(isoMatch[2], 10)).padStart(2, "0");
    return { year: y, month: m, ym: `${y}-${m}` };
  }

  // Formato BR DD/MM/AAAA
  const brMatch = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (brMatch) {
    const y = parseInt(brMatch[3], 10);
    const m = String(parseInt(brMatch[2], 10)).padStart(2, "0");
    return { year: y, month: m, ym: `${y}-${m}` };
  }

  return { year: null, month: null, ym: "SEM_DATA" };
}

function formatDateCell(val) {
  if (val instanceof Date && !isNaN(val)) {
    return val.toLocaleDateString("pt-BR");
  }
  return val;
}

function enrichRows(sheetName, rows) {
  return rows.map((rawRow) => {
    const cleanRow = {};
    Object.keys(rawRow).forEach((k) => {
      cleanRow[k.trim()] = formatDateCell(rawRow[k]);
    });

    const rawDate = rawRow["Data Entrada"] ?? rawRow["DT_REC"] ?? rawRow["DATA DO RECEBIMENTO"] ?? rawRow["DATA EMISSÃO"];
    const { year, ym } = extractYearMonth(rawDate);

    const alerts = [];
    if (year && (year < 2024 || year > 2027)) {
      alerts.push(`Data atípica (${year})`);
    }

    if ("Vlr_Unt" in cleanRow && "Qty_Recebido" in cleanRow && "Vlr_Total" in cleanRow) {
      const unit = parseNumber(cleanRow["Vlr_Unt"]);
      const qty = parseNumber(cleanRow["Qty_Recebido"]);
      const total = parseNumber(cleanRow["Vlr_Total"]);
      if (unit > 0 && qty > 0 && Math.abs(unit * qty - total) > 0.05) {
        alerts.push("Dif. cálculo total");
      }

      const cod = normalizeText(cleanRow["Código"]);
      if (cod && state.bmpPrices[cod]) {
        const bmpUnit = state.bmpPrices[cod];
        if (Math.abs(unit - bmpUnit) > 0.02) {
          alerts.push(`Preço ≠ BMP (R$ ${bmpUnit.toFixed(2)})`);
        }
      }
    }

    if (sheetName === "DIV" && !normalizeText(cleanRow["PRODUTO"])) {
      alerts.push("Produto vazio");
    }

    return {
      ...cleanRow,
      _ano: year ? String(year) : "SEM_DATA",
      _ym: ym,
      _auditoria: alerts.join(" | ")
    };
  });
}

function populateDateFilters(sheetName) {
  const rows = state.sheets[sheetName] || [];
  const years = [...new Set(rows.map((r) => r._ano))].sort();

  yearFilter.innerHTML = `<option value="ALL">Todos os anos</option>`;
  years.forEach((y) => {
    const opt = document.createElement("option");
    opt.value = y;
    opt.textContent = y === "SEM_DATA" ? "Sem data" : `Ano ${y}`;
    yearFilter.appendChild(opt);
  });

  populateMonthFilter(sheetName, "ALL");
}

function populateMonthFilter(sheetName, selectedYear) {
  const rows = (state.sheets[sheetName] || []).filter(
    (r) => selectedYear === "ALL" || r._ano === selectedYear
  );
  const months = [...new Set(rows.map((r) => r._ym))].sort();

  monthFilter.innerHTML = `<option value="ALL">Todos os meses</option>`;
  months.forEach((ym) => {
    const opt = document.createElement("option");
    opt.value = ym;
    opt.textContent = ym === "SEM_DATA" ? "Sem data" : formatMonthLabel(ym);
    monthFilter.appendChild(opt);
  });
}

function formatMonthLabel(ym) {
  const parts = ym.split("-");
  if (parts.length !== 2) return ym;
  const monthNames = {
    "01": "Jan", "02": "Fev", "03": "Mar", "04": "Abr",
    "05": "Mai", "06": "Jun", "07": "Jul", "08": "Ago",
    "09": "Set", "10": "Out", "11": "Nov", "12": "Dez"
  };
  return `${monthNames[parts[1]] || parts[1]}/${parts[0]}`;
}

function findColumn(rows, candidates) {
  if (!rows.length) return null;
  const cols = Object.keys(rows[0]).filter((c) => !c.startsWith("_"));
  for (const cand of candidates) {
    const found = cols.find((c) => c.toUpperCase() === cand.toUpperCase());
    if (found) return found;
  }
  return null;
}

function formatBRL(num) {
  return num.toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
}

function renderDashboard() {
  const sheetName = sheetSelect.value;
  if (!sheetName || !state.sheets[sheetName]) return;

  state.currentSheet = sheetName;
  const selectedYear = yearFilter.value;
  const selectedMonth = monthFilter.value;
  const query = searchInput.value.trim().toLowerCase();
  const onlyAlerts = onlyAlertsCheck.checked;

  const filtered = state.sheets[sheetName].filter((row) => {
    if (selectedYear !== "ALL" && row._ano !== selectedYear) return false;
    if (selectedMonth !== "ALL" && row._ym !== selectedMonth) return false;
    if (onlyAlerts && !row._auditoria) return false;
    if (query) {
      const match = Object.entries(row).some(([k, v]) => {
        if (k.startsWith("_")) return false;
        return String(v).toLowerCase().includes(query);
      });
      if (!match) return false;
    }
    return true;
  });

  state.filteredRows = filtered;

  const totalCol = findColumn(filtered, ["Vlr_Total", "VLR_TOTAL", "VL C/ IPI"]);
  const sumTotal = totalCol
    ? filtered.reduce((acc, r) => acc + parseNumber(r[totalCol]), 0)
    : 0;
  const alertCount = filtered.filter((r) => Boolean(r._auditoria)).length;

  document.getElementById("kpiRows").textContent = filtered.length.toLocaleString("pt-BR");
  document.getElementById("kpiTotal").textContent = formatBRL(sumTotal);
  document.getElementById("kpiAlerts").textContent = alertCount.toLocaleString("pt-BR");

  renderCharts(filtered, totalCol);
  renderTable(filtered);
}

function renderCharts(rows, totalCol) {
  // Gráfico 1: Separado por mês (AAAA-MM) em ordem cronológica
  const monthlyMap = {};
  rows.forEach((r) => {
    const key = r._ym || "SEM_DATA";
    monthlyMap[key] = (monthlyMap[key] || 0) + (totalCol ? parseNumber(r[totalCol]) : 1);
  });

  const sortedMonths = Object.keys(monthlyMap).sort();
  const monthLabels = sortedMonths.map((ym) => (ym === "SEM_DATA" ? "Sem data" : formatMonthLabel(ym)));
  const monthValues = sortedMonths.map((ym) => monthlyMap[ym]);

  document.getElementById("chart1Title").textContent = totalCol
    ? `Valor por Mês (${totalCol})`
    : "Quantidade de Registros por Mês";

  // Gráfico 2: Distribuição por categoria / conferente / tipo
  const grpCol = findColumn(rows, ["TIPO DE DIVERGÊNCIA", "Conferido Por", "VISTO CONFERÊNCIA", "Status", "UN_Medida", "UN"]);
  const map2 = {};
  rows.forEach((r) => {
    const k2 = grpCol ? (normalizeText(r[grpCol]) || "NÃO INFORMADO") : (r._ym || "SEM_DATA");
    map2[k2] = (map2[k2] || 0) + 1;
  });
  const top2 = Object.entries(map2).sort((a, b) => b[1] - a[1]).slice(0, 7);

  if (state.chart1) state.chart1.destroy();
  if (state.chart2) state.chart2.destroy();

  state.chart1 = new Chart(document.getElementById("chart1"), {
    type: "bar",
    data: {
      labels: monthLabels,
      datasets: [{
        label: totalCol ? "Valor (R$)" : "Registros",
        data: monthValues,
        backgroundColor: "#38bdf8",
        borderRadius: 6
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false }
      },
      scales: {
        x: { ticks: { color: "#f1f5f9" }, grid: { display: false } },
        y: { ticks: { color: "#94a3b8" }, grid: { color: "#26334d" } }
      }
    }
  });

  state.chart2 = new Chart(document.getElementById("chart2"), {
    type: "doughnut",
    data: {
      labels: top2.map((i) => i[0]),
      datasets: [{
        data: top2.map((i) => i[1]),
        backgroundColor: ["#38bdf8", "#22c55e", "#f59e0b", "#a855f7", "#ec4899", "#14b8a6", "#64748b"],
        borderWidth: 0
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          position: "right",
          labels: { color: "#f1f5f9", boxWidth: 12, font: { size: 11 } }
        }
      }
    }
  });
}

function renderTable(rows) {
  const container = document.getElementById("tableContainer");
  const note = document.getElementById("tableCountNote");

  if (!rows.length) {
    note.textContent = "";
    container.innerHTML = `<div class="empty-state">Nenhum registro encontrado com os filtros aplicados.</div>`;
    return;
  }

  const limit = 250;
  const slice = rows.slice(0, limit);
  note.textContent = rows.length > limit
    ? `(exibindo ${limit} de ${rows.length} linhas)`
    : `(${rows.length} linhas)`;

  const headers = Object.keys(slice[0]).filter((k) => !k.startsWith("_"));

  let html = "<table><thead><tr><th>Auditoria</th>";
  headers.forEach((h) => {
    html += `<th>${escapeHtml(h)}</th>`;
  });
  html += "</tr></thead><tbody>";

  slice.forEach((row) => {
    const hasAlert = Boolean(row._auditoria);
    html += `<tr class="${hasAlert ? "row-alert" : ""}">`;
    html += `<td>${hasAlert ? `<span class="badge-alert">${escapeHtml(row._auditoria)}</span>` : "OK"}</td>`;
    headers.forEach((h) => {
      html += `<td>${escapeHtml(row[h])}</td>`;
    });
    html += "</tr>";
  });

  html += "</tbody></table>";
  container.innerHTML = html;
}

function exportFilteredCsv() {
  if (!state.filteredRows.length) return;
  const cleanRows = state.filteredRows.map((row) => {
    const out = { Auditoria: row._auditoria || "OK" };
    Object.keys(row).forEach((k) => {
      if (!k.startsWith("_")) out[k] = row[k];
    });
    return out;
  });

  const ws = XLSX.utils.json_to_sheet(cleanRows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, state.currentSheet || "Dados");
  XLSX.writeFile(wb, `export_${state.currentSheet || "recebimento"}.csv`, { bookType: "csv" });
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
