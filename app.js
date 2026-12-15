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

  const str = String(val).trim();
  const isoMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    const y = parseInt(isoMatch[1], 10);
    const m = String(parseInt(isoMatch[2], 10)).padStart(2, "0");
    return { year: y, month: m, ym: `${y}-${m}` };
  }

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

function getRowAlertText(row) {
  const parts = [];
  if (row._manualDiv) {
    parts.push(row._manualObs ? `${row._manualDiv} (${row._manualObs})` : row._manualDiv);
  }
  if (row._autoAlerts) {
    parts.push(row._autoAlerts);
  }
  return parts.join(" | ");
}

function enrichRows(sheetName, rows) {
  return rows.map((rawRow, idx) => {
    const cleanRow = {};
    Object.keys(rawRow).forEach((k) => {
      cleanRow[k.trim()] = formatDateCell(rawRow[k]);
    });

    const rawDate =
      rawRow["Data Entrada"] ??
      rawRow["DT_REC"] ??
      rawRow["DATA DO RECEBIMENTO"] ??
      rawRow["DATA EMISSÃO"];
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
      _rowId: `${sheetName}_${idx}`,
      _ano: year ? String(year) : "SEM_DATA",
      _ym: ym,
      _autoAlerts: alerts.join(" | "),
      _manualDiv: "",
      _manualObs: ""
    };
  });
}

function populateDateFilters(sheetName) {
  const rows = state.sheets[sheetName] || [];
  const years = [...new Set(rows.map((r) => r._ano))].sort();

  yearFilter.innerHTML = `<option value="ALL">Ano: Todos</option>`;
  years.forEach((y) => {
    const opt = document.createElement("option");
    opt.value = y;
    opt.textContent = y === "SEM_DATA" ? "Ano: Sem data" : `Ano: ${y}`;
    yearFilter.appendChild(opt);
  });

  populateMonthFilter(sheetName, "ALL");
}

function populateMonthFilter(sheetName, selectedYear) {
  const rows = (state.sheets[sheetName] || []).filter(
    (r) => selectedYear === "ALL" || r._ano === selectedYear
  );
  const months = [...new Set(rows.map((r) => r._ym))].sort();

  monthFilter.innerHTML = `<option value="ALL">Mês: Todos</option>`;
  months.forEach((ym) => {
    const opt = document.createElement("option");
    opt.value = ym;
    opt.textContent = ym === "SEM_DATA" ? "Mês: Sem data" : `Mês: ${formatMonthLabel(ym)}`;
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

function applyVisualScale(values, scaleMode) {
  if (scaleMode !== "cap_p90" || !values.length) return values;
  const positives = values.filter((v) => v > 0).sort((a, b) => a - b);
  if (positives.length < 3) return values;
  const mid = positives[Math.floor(positives.length / 2)];
  const cap = mid * 3;
  return values.map((v) => (v > cap ? cap : v));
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
    const alertText = getRowAlertText(row);
    if (onlyAlerts && !alertText) return false;
    if (query) {
      const match =
        Object.entries(row).some(([k, v]) => {
          if (k.startsWith("_")) return false;
          return String(v).toLowerCase().includes(query);
        }) || alertText.toLowerCase().includes(query);
      if (!match) return false;
    }
    return true;
  });

  state.filteredRows = filtered;

  const totalCol = findColumn(filtered, ["Vlr_Total", "VLR_TOTAL", "VL C/ IPI"]);
  const sumTotal = totalCol
    ? filtered.reduce((acc, r) => acc + parseNumber(r[totalCol]), 0)
    : 0;
  const alertCount = filtered.filter((r) => Boolean(getRowAlertText(r))).length;

  document.getElementById("kpiRows").textContent = filtered.length.toLocaleString("pt-BR");
  document.getElementById("kpiTotal").textContent = formatBRL(sumTotal);
  document.getElementById("kpiAlerts").textContent = alertCount.toLocaleString("pt-BR");

  renderChartByMode("chart1", chart1Mode.value, chart1Scale.value, "chart1Title", filtered, totalCol, "chart1");
  renderChartByMode("chart2", chart2Mode.value, chart2Scale.value, "chart2Title", filtered, totalCol, "chart2");
  renderTable(filtered);
}

function buildChartConfig(mode, rows, totalCol) {
  if (mode === "month_bar" || mode === "month_line") {
    const monthlyMap = {};
    rows.forEach((r) => {
      const key = r._ym || "SEM_DATA";
      monthlyMap[key] = (monthlyMap[key] || 0) + (totalCol ? parseNumber(r[totalCol]) : 1);
    });
    const sorted = Object.keys(monthlyMap).sort();
    return {
      title: totalCol ? `Valor por Mês (${totalCol})` : "Registos por Mês",
      type: mode === "month_line" ? "line" : "bar",
      horizontal: false,
      labels: sorted.map((ym) => (ym === "SEM_DATA" ? "Sem data" : formatMonthLabel(ym))),
      values: sorted.map((ym) => monthlyMap[ym])
    };
  }

  if (mode === "supplier_bar") {
    const supCol = findColumn(rows, ["Fornecedor", "FORNECEDOR", "EMPRESA"]);
    const agg = {};
    rows.forEach((r) => {
      const k = supCol ? (normalizeText(r[supCol]) || "NÃO INFORMADO") : (r._ym || "SEM_DATA");
      agg[k] = (agg[k] || 0) + (totalCol ? parseNumber(r[totalCol]) : 1);
    });
    const top = Object.entries(agg).sort((a, b) => b[1] - a[1]).slice(0, 8);
    return {
      title: totalCol ? "Top 8 Fornecedores por Valor" : "Top 8 Fornecedores (Qtd.)",
      type: "bar",
      horizontal: true,
      labels: top.map((x) => x[0]),
      values: top.map((x) => x[1])
    };
  }

  const grpCol = findColumn(rows, [
    "TIPO DE DIVERGÊNCIA",
    "Conferido Por",
    "VISTO CONFERÊNCIA",
    "Status",
    "UN_Medida",
    "UN"
  ]);
  const agg = {};
  rows.forEach((r) => {
    const k =
      normalizeText(r._manualDiv) ||
      (grpCol ? normalizeText(r[grpCol]) : "") ||
      "SEM CATEGORIA";
    agg[k] = (agg[k] || 0) + 1;
  });
  const top = Object.entries(agg).sort((a, b) => b[1] - a[1]).slice(0, 8);
  const isDoughnut = mode === "category_doughnut";

  return {
    title: grpCol ? `Distribuição — ${grpCol}` : "Distribuição por Divergências",
    type: isDoughnut ? "doughnut" : "bar",
    horizontal: false,
    labels: top.map((x) => x[0]),
    values: top.map((x) => x[1])
  };
}

function renderChartByMode(canvasId, mode, scaleMode, titleId, rows, totalCol, stateKey) {
  const cfg = buildChartConfig(mode, rows, totalCol);
  const realValues = cfg.values;
  const visualValues = applyVisualScale(realValues, scaleMode);
  const suffix = scaleMode === "cap_p90" ? " • Escala ajustada" : "";

  document.getElementById(titleId).textContent = cfg.title + suffix;

  if (state[stateKey]) {
    state[stateKey].destroy();
  }

  const palette = [
    "#38bdf8", "#10b981", "#f59e0b", "#818cf8",
    "#ec4899", "#14b8a6", "#fb7185", "#64748b"
  ];

  const ctx = document.getElementById(canvasId);
  const isDoughnut = cfg.type === "doughnut";

  state[stateKey] = new Chart(ctx, {
    type: cfg.type,
    data: {
      labels: cfg.labels,
      datasets: [{
        label: cfg.title,
        data: visualValues,
        backgroundColor: isDoughnut ? palette : "rgba(56, 189, 248, 0.85)",
        borderColor: cfg.type === "line" ? "#38bdf8" : "#11192b",
        borderWidth: cfg.type === "line" ? 2.5 : isDoughnut ? 1.5 : 0,
        borderRadius: cfg.type === "bar" ? 6 : 0,
        pointRadius: cfg.type === "line" ? 3.5 : 0,
        pointBackgroundColor: "#38bdf8",
        tension: 0.3,
        fill: false
      }]
    },
    options: {
      indexAxis: cfg.horizontal ? "y" : "x",
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          display: isDoughnut,
          position: "right",
          labels: { color: "#e2e8f0", boxWidth: 11, padding: 10, font: { size: 11 } }
        },
        tooltip: {
          backgroundColor: "#0c1322",
          titleColor: "#f8fafc",
          bodyColor: "#cbd5e1",
          borderColor: "rgba(148, 163, 184, 0.25)",
          borderWidth: 1,
          callbacks: {
            label: (context) => {
              const actual = realValues[context.dataIndex] ?? 0;
              const wasCapped = visualValues[context.dataIndex] !== actual;
              const formatted = totalCol
                ? formatBRL(actual)
                : actual.toLocaleString("pt-BR");
              return wasCapped
                ? `Valor real: ${formatted} (pico ajustado)`
                : `${context.dataset.label}: ${formatted}`;
            }
          }
        }
      },
      scales: isDoughnut
        ? {}
        : {
            x: {
              ticks: {
                color: cfg.horizontal ? "#94a3b8" : "#e2e8f0",
                font: { size: 10.5 },
                maxRotation: 30,
                minRotation: 0
              },
              grid: { color: cfg.horizontal ? "rgba(148, 163, 184, 0.1)" : "transparent" }
            },
            y: {
              ticks: {
                color: cfg.horizontal ? "#e2e8f0" : "#94a3b8",
                font: { size: 10.5 },
                callback: (v) => {
                  if (cfg.horizontal || !totalCol) return v;
                  if (v >= 1e6) return `R$ ${(v / 1e6).toFixed(1)}M`;
                  if (v >= 1e3) return `R$ ${(v / 1e3).toFixed(0)}k`;
                  return `R$ ${v}`;
                }
              },
              grid: { color: cfg.horizontal ? "transparent" : "rgba(148, 163, 184, 0.1)" }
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
    container.innerHTML = `<div class="empty-state"><p>Nenhum registo encontrado.</p><span>Tenta alterar os filtros ativos.</span></div>`;
    return;
  }

  const limit = 250;
  const slice = rows.slice(0, limit);
  note.textContent =
    rows.length > limit
      ? `${limit} de ${rows.length} linhas`
      : `${rows.length} linhas`;

  const headers = Object.keys(slice[0]).filter((k) => !k.startsWith("_"));

  let html = "<table><thead><tr><th>Divergência / Ação</th>";
  headers.forEach((h) => {
    html += `<th>${escapeHtml(h)}</th>`;
  });
  html += "</tr></thead><tbody>";

  slice.forEach((row) => {
    const alertText = getRowAlertText(row);
    html += `<tr class="${alertText ? "row-alert" : ""}">`;
    html += `<td>`;
    if (alertText) {
      html += `<span class="badge-alert">${escapeHtml(alertText)}</span>`;
    }
    html += `<button type="button" class="btn-row-div" data-rowid="${escapeHtml(row._rowId)}">+ Divergência</button>`;
    html += `</td>`;
    headers.forEach((h) => {
      html += `<td>${escapeHtml(row[h])}</td>`;
    });
    html += "</tr>";
  });

  html += "</tbody></table>";
  container.innerHTML = html;

  container.querySelectorAll(".btn-row-div").forEach((btn) => {
    btn.addEventListener("click", () => openDivModal(btn.dataset.rowid));
  });
}

function findRowById(rowId) {
  const sheetName = state.currentSheet;
  if (!sheetName || !state.sheets[sheetName]) return null;
  return state.sheets[sheetName].find((r) => r._rowId === rowId) || null;
}

function openDivModal(rowId) {
  const row = findRowById(rowId);
  if (!row) return;

  state.editingRowId = rowId;

  const refInfo = [
    row["N° Nota Fiscal"] || row["NF"] ? `NF: ${row["N° Nota Fiscal"] || row["NF"]}` : "",
    row["Código"] || row["CÓDIGO"] ? `Cód: ${row["Código"] || row["CÓDIGO"]}` : "",
    row["Fornecedor"] || row["FORNECEDOR"] || ""
  ]
    .filter(Boolean)
    .join(" • ");

  divModalContext.textContent = refInfo ? `Linha: ${refInfo}` : `Aba: ${state.currentSheet}`;

  const presetValues = [...divTypeSelect.options].map((o) => o.value).filter((v) => v !== "OUTRA");
  if (row._manualDiv && presetValues.includes(row._manualDiv)) {
    divTypeSelect.value = row._manualDiv;
    customDivBox.classList.add("hidden");
    customDivInput.value = "";
  } else if (row._manualDiv) {
    divTypeSelect.value = "OUTRA";
    customDivBox.classList.remove("hidden");
    customDivInput.value = row._manualDiv;
  } else {
    divTypeSelect.value = "MARGEM DE PREÇO";
    customDivBox.classList.add("hidden");
    customDivInput.value = "";
  }

  divObsInput.value = row._manualObs || "";
  divModal.classList.remove("hidden");
}

function closeDivModal() {
  state.editingRowId = null;
  divModal.classList.add("hidden");
}

function handleSaveDiv(e) {
  e.preventDefault();
  const row = findRowById(state.editingRowId);
  if (!row) return;

  const chose
