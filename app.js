const state = {
  sheets: {},          // { nomeAba: [ { ...colunas, _auditoria, _ano } ] }
  bmpPrices: {},       // { codigo: vlUnit }
  currentSheet: null,
  filteredRows: [],
  chart1: null,
  chart2: null
};

const fileInput = document.getElementById("fileInput");
const sheetSelect = document.getElementById("sheetSelect");
const yearFilter = document.getElementById("yearFilter");
const searchInput = document.getElementById("searchInput");
const onlyAlertsCheck = document.getElementById("onlyAlertsCheck");
const exportCsvBtn = document.getElementById("exportCsvBtn");
const statusText = document.getElementById("statusText");

fileInput.addEventListener("change", handleFileUpload);
sheetSelect.addEventListener("change", () => {
  populateYearFilter(sheetSelect.value);
  renderDashboard();
});
yearFilter.addEventListener("change", renderDashboard);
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

    // 1. Extrai todas as abas
    workbook.SheetNames.forEach((name) => {
      const sheet = workbook.Sheets[name];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
      state.sheets[name] = rows;
    });

    // 2. Se existir a aba BMP, cria índice de preços unitários para cruzamento
    if (state.sheets["BMP"]) {
      state.sheets["BMP"].forEach((row) => {
        const cod = normalizeText(row["Cód EBF"]);
        const price = parseNumber(row["VL UNIT"]);
        if (cod && price > 0 && !state.bmpPrices[cod]) {
          state.bmpPrices[cod] = price;
        }
      });
    }

    // 3. Aplica limpeza e auditoria em todas as abas
    workbook.SheetNames.forEach((name) => {
      state.sheets[name] = enrichRows(name, state.sheets[name]);
    });

    // 4. Atualiza seletor de abas
    sheetSelect.innerHTML = "";
    workbook.SheetNames.forEach((name) => {
      const opt = document.createElement("option");
      opt.value = name;
      opt.textContent = `${name} (${state.sheets[name].length})`;
      sheetSelect.appendChild(opt);
    });

    sheetSelect.disabled = false;
    yearFilter.disabled = false;
    searchInput.disabled = false;
    onlyAlertsCheck.disabled = false;
    exportCsvBtn.disabled = false;

    document.getElementById("kpiSheets").textContent = workbook.SheetNames.length;
    statusText.textContent = `Planilha importada: ${file.name} (${workbook.SheetNames.length} abas)`;

    const initialSheet = workbook.SheetNames.includes("EBF") ? "EBF" : workbook.SheetNames[0];
    sheetSelect.value = initialSheet;
    populateYearFilter(initialSheet);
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

function extractYear(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val)) {
    return val.getFullYear();
  }
  const str = String(val).trim();
  const isoMatch = str.match(/^(\d{4})[-/]\d{2}[-/]\d{2}/);
  if (isoMatch) return parseInt(isoMatch[1], 10);
  const brMatch = str.match(/^\d{2}[-/]\d{2}[-/](\d{4})/);
  if (brMatch) return parseInt(brMatch[1], 10);
  return null;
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

    const alerts = [];
    const dateVal = cleanRow["Data Entrada"] || cleanRow["DT_REC"] || cleanRow["DATA DO RECEBIMENTO"];
    const year = extractYear(rawRow["Data Entrada"] || rawRow["DT_REC"] || rawRow["DATA DO RECEBIMENTO"]);

    if (year && (year < 2024 || year > 2027)) {
      alerts.push(`Data atípica (${year})`);
    }

    // Validação matemática: Vlr_Unt * Qty_Recebido vs Vlr_Total
    if ("Vlr_Unt" in cleanRow && "Qty_Recebido" in cleanRow && "Vlr_Total" in cleanRow) {
      const unit = parseNumber(cleanRow["Vlr_Unt"]);
      const qty = parseNumber(cleanRow["Qty_Recebido"]);
      const total = parseNumber(cleanRow["Vlr_Total"]);
      if (unit > 0 && qty > 0 && Math.abs(unit * qty - total) > 0.05) {
        alerts.push("Dif. cálculo total");
      }

      // Cruzamento com BMP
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
      _auditoria: alerts.join(" | ")
    };
  });
}

function populateYearFilter(sheetName) {
  const rows = state.sheets[sheetName] || [];
  const years = [...new Set(rows.map((r) => r._ano))].sort();

  yearFilter.innerHTML = `<option value="ALL">Todos os anos (${rows.length})</option>`;
  years.forEach((y) => {
    const opt = document.createElement("option");
    opt.value = y;
    opt.textContent = y === "SEM_DATA" ? "Sem data" : `Ano ${y}`;
    yearFilter.appendChild(opt);
  });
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
  const query = searchInput.value.trim().toLowerCase();
  const onlyAlerts = onlyAlertsCheck.checked;

  const filtered = state.sheets[sheetName].filter((row) => {
    if (selectedYear !== "ALL" && row._ano !== selectedYear) return false;
    if (onlyAlerts && !row._auditoria) return false;
    if (query) {
      const match = Object.entries(row).some(([k, v]) => {
        if (k === "_ano") return false;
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
  const catCol = findColumn(rows, ["Fornecedor", "FORNECEDOR", "TIPO DE DIVERGÊNCIA", "SETOR", "EMPRESA"]);
  const grpCol = findColumn(rows, ["TIPO DE DIVERGÊNCIA", "Conferido Por", "VISTO CONFERÊNCIA", "Status", "UN_Medida", "UN"]);

  const map1 = {};
  const map2 = {};

  rows.forEach((r) => {
    if (catCol) {
      const key1 = normalizeText(r[catCol]) || "NÃO INFORMADO";
      map1[key1] = (map1[key1] || 0) + (totalCol ? parseNumber(r[totalCol]) : 1);
    }
    if (grpCol) {
      const key2 = normalizeText(r[grpCol]) || "NÃO INFORMADO";
      map2[key2] = (map2[key2] || 0) + 1;
    }
  });

  const top1 = Object.entries(map1).sort((a, b) => b[1] - a[1]).slice(0, 8);
  const top2 = Object.entries(map2).sort((a, b) => b[1] - a[1]).slice(0, 8);

  if (state.chart1) state.chart1.destroy();
  if (state.chart2) state.chart2.destroy();

  state.chart1 = new Chart(document.getElementById("chart1"), {
    type: "bar",
    data: {
      labels: top1.map((i) => i[0]),
      datasets: [{
        label: totalCol ? `Total (${totalCol})` : "Ocorrências",
        data: top1.map((i) => i[1]),
        backgroundColor: "#38bdf8",
        borderRadius: 6
      }]
    },
    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        x: { ticks: { color: "#94a3b8" }, grid: { color: "#26334d" } },
        y: { ticks: { color: "#f1f5f9" }, grid: { display: false } }
      }
    }
  });

  state.chart2 = new Chart(document.getElementById("chart2"), {
    type: "doughnut",
    data: {
      labels: top2.map((i) => i[0]),
      datasets: [{
        data: top2.map((i) => i[1]),
        backgroundColor: ["#38bdf8", "#22c55e", "#f59e0b", "#a855f7", "#ec4899", "#14b8a6", "#f97316", "#64748b"],
        borderWidth: 0
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          position: "right",
          labels: { color: "#f1f5f9", boxWidth: 12 }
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
