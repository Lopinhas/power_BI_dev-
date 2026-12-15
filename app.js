"use strict";

/*
 * CONTROLE DE RECEBIMENTO — BI SUITE
 */

const state = {
  sheets: {},
  bmpPrices: {},
  currentSheet: null,
  filteredRows: [],
  editingRowId: null,
  chart1: null,
  chart2: null
};

const $ = (id) => document.getElementById(id);

const fileInput = $("fileInput");
const sheetSelect = $("sheetSelect");
const yearFilter = $("yearFilter");
const monthFilter = $("monthFilter");
const searchInput = $("searchInput");
const onlyAlertsCheck = $("onlyAlertsCheck");
const exportCsvBtn = $("exportCsvBtn");
const statusText = $("statusText");

const chart1Mode = $("chart1Mode");
const chart1Scale = $("chart1Scale");
const chart2Mode = $("chart2Mode");
const chart2Scale = $("chart2Scale");

const divModal = $("divModal");
const closeModalBtn = $("closeModalBtn");
const divForm = $("divForm");
const divTypeSelect = $("divTypeSelect");
const customDivBox = $("customDivBox");
const customDivInput = $("customDivInput");
const divObsInput = $("divObsInput");
const clearDivBtn = $("clearDivBtn");
const divModalContext = $("divModalContext");

function setStatus(message, isError = false) {
  statusText.textContent = message;
  statusText.style.color = isError ? "#f87171" : "";
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (char) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;"
  })[char]);
}

function normalizeText(value) {
  if (value === null || value === undefined) return "";
  return String(value).trim().replace(/\s+/g, " ").toUpperCase();
}

function parseNumber(value) {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }

  if (value === null || value === undefined || value === "") {
    return 0;
  }

  let str = String(value)
    .trim()
    .replace(/\s/g, "")
    .replace(/[R$]/gi, "");

  if (!str) return 0;

  if (str.includes(",") && str.includes(".")) {
    str = str.replace(/\./g, "").replace(",", ".");
  } else if (str.includes(",")) {
    str = str.replace(",", ".");
  }

  const number = Number(str.replace(/[^\d.-]/g, ""));
  return Number.isFinite(number) ? number : 0;
}

function formatBRL(value) {
  return Number(value || 0).toLocaleString("pt-BR", {
    style: "currency",
    currency: "BRL"
  });
}

function toDateParts(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return {
      year: value.getFullYear(),
      month: String(value.getMonth() + 1).padStart(2, "0")
    };
  }

  if (typeof value === "number" && window.XLSX?.SSF) {
    const parsed = window.XLSX.SSF.parse_date_code(value);

    if (parsed?.y && parsed?.m) {
      return {
        year: parsed.y,
        month: String(parsed.m).padStart(2, "0")
      };
    }
  }

  const text = String(value ?? "").trim();

  let match = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);

  if (match) {
    return {
      year: Number(match[1]),
      month: String(Number(match[2])).padStart(2, "0")
    };
  }

  match = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);

  if (match) {
    return {
      year: Number(match[3]),
      month: String(Number(match[2])).padStart(2, "0")
    };
  }

  return {
    year: null,
    month: null
  };
}

function formatDateCell(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.toLocaleDateString("pt-BR");
  }

  return value;
}

function getDateValue(row) {
  const keys = [
    "Data Entrada",
    "DT_REC",
    "DATA DO RECEBIMENTO",
    "DATA EMISSÃO",
    "DATA EMISSAO",
    "DATA",
    "DT_ENTRADA"
  ];

  for (const key of keys) {
    if (
      row[key] !== undefined &&
      row[key] !== null &&
      row[key] !== ""
    ) {
      return row[key];
    }
  }

  const found = Object.keys(row).find((key) =>
    /DATA|DT[_ ]/.test(normalizeText(key))
  );

  return found ? row[found] : "";
}

function getRowAlertText(row) {
  const messages = [];

  if (row._manualDiv) {
    messages.push(
      row._manualObs
        ? `${row._manualDiv} (${row._manualObs})`
        : row._manualDiv
    );
  }

  if (row._autoAlerts) {
    messages.push(row._autoAlerts);
  }

  return messages.join(" | ");
}

function findColumn(rows, candidates) {
  if (!rows.length) return null;

  const columns = Object.keys(rows[0]).filter(
    (key) => !key.startsWith("_")
  );

  for (const candidate of candidates) {
    const found = columns.find(
      (column) =>
        normalizeText(column) === normalizeText(candidate)
    );

    if (found) return found;
  }

  return null;
}

function enrichRows(sheetName, rows) {
  return rows.map((rawRow, index) => {
    const cleanRow = {};

    Object.keys(rawRow).forEach((key) => {
      const cleanKey = String(key).trim();
      cleanRow[cleanKey] = formatDateCell(rawRow[key]);
    });

    const dateParts = toDateParts(getDateValue(rawRow));

    const ym =
      dateParts.year && dateParts.month
        ? `${dateParts.year}-${dateParts.month}`
        : "SEM_DATA";

    const alerts = [];

    if (
      dateParts.year &&
      (dateParts.year < 2024 || dateParts.year > 2027)
    ) {
      alerts.push(`Data atípica (${dateParts.year})`);
    }

    const unitCol = findColumn(
      [cleanRow],
      ["Vlr_Unt", "VL UNIT", "VALOR UNITÁRIO"]
    );

    const qtyCol = findColumn(
      [cleanRow],
      ["Qty_Recebido", "QTY_RECEBIDO", "QUANTIDADE"]
    );

    const totalCol = findColumn(
      [cleanRow],
      ["Vlr_Total", "VLR_TOTAL", "VL C/ IPI"]
    );

    if (unitCol && qtyCol && totalCol) {
      const unit = parseNumber(cleanRow[unitCol]);
      const quantity = parseNumber(cleanRow[qtyCol]);
      const total = parseNumber(cleanRow[totalCol]);

      if (
        unit > 0 &&
        quantity > 0 &&
        Math.abs(unit * quantity - total) > 0.05
      ) {
        alerts.push("Diferença no cálculo do total");
      }

      const codeCol = findColumn(
        [cleanRow],
        ["Código", "Cód EBF", "CÓDIGO"]
      );

      const code = codeCol
        ? normalizeText(cleanRow[codeCol])
        : "";

      if (
        code &&
        state.bmpPrices[code] &&
        unit > 0 &&
        Math.abs(unit - state.bmpPrices[code]) > 0.02
      ) {
        alerts.push(
          `Preço diferente do BMP (${formatBRL(state.bmpPrices[code])})`
        );
      }
    }

    if (
      normalizeText(sheetName) === "DIV" &&
      !normalizeText(cleanRow["PRODUTO"] || cleanRow["Produto"])
    ) {
      alerts.push("Produto não informado");
    }

    return {
      ...cleanRow,
      _rowId: `${sheetName}_${index}`,
      _ano: dateParts.year ? String(dateParts.year) : "SEM_DATA",
      _ym: ym,
      _autoAlerts: alerts.join(" | "),
      _manualDiv: "",
      _manualObs: ""
    };
  });
}
function handleFileUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  if (!window.XLSX) {
    setStatus(
      "Não foi possível carregar a biblioteca Excel. Verifique sua internet e atualize a página.",
      true
    );
    return;
  }

  const extension = file.name.split(".").pop().toLowerCase();

  if (!["xlsx", "xls", "csv"].includes(extension)) {
    setStatus(
      "Formato não suportado. Selecione um arquivo XLSX, XLS ou CSV.",
      true
    );
    return;
  }

  setStatus(`Lendo ${file.name}...`);

  const reader = new FileReader();

  reader.onerror = () => {
    setStatus(
      "Falha ao ler o arquivo. Tente selecioná-lo novamente.",
      true
    );
  };

  reader.onload = (loadEvent) => {
    try {
      const data = new Uint8Array(loadEvent.target.result);

      const workbook = XLSX.read(data, {
        type: "array",
        cellDates: true,
        raw: false
      });

      if (!workbook.SheetNames?.length) {
        throw new Error("O arquivo não contém abas com dados.");
      }

      state.sheets = {};
      state.bmpPrices = {};

      workbook.SheetNames.forEach((name) => {
        const worksheet = workbook.Sheets[name];

        const json = XLSX.utils.sheet_to_json(worksheet, {
          defval: "",
          raw: true,
          blankrows: false
        });

        state.sheets[name] = json;
      });

      const bmpSheet = workbook.SheetNames.find(
        (name) => normalizeText(name) === "BMP"
      );

      if (bmpSheet) {
        state.sheets[bmpSheet].forEach((row) => {
          const code = normalizeText(
            row["Cód EBF"] ??
            row["Código"] ??
            row["CODIGO"]
          );

          const price = parseNumber(
            row["VL UNIT"] ??
            row["Vlr_Unt"] ??
            row["VALOR UNITARIO"]
          );

          if (code && price > 0 && !state.bmpPrices[code]) {
            state.bmpPrices[code] = price;
          }
        });
      }

      workbook.SheetNames.forEach((name) => {
        state.sheets[name] = enrichRows(
          name,
          state.sheets[name]
        );
      });

      sheetSelect.innerHTML = "";

      workbook.SheetNames.forEach((name) => {
        const option = document.createElement("option");

        option.value = name;
        option.textContent =
          `${name} (${state.sheets[name].length})`;

        sheetSelect.appendChild(option);
      });

      [
        sheetSelect,
        yearFilter,
        monthFilter,
        searchInput,
        onlyAlertsCheck,
        exportCsvBtn
      ].forEach((element) => {
        element.disabled = false;
      });

      $("kpiSheets").textContent =
        workbook.SheetNames.length.toLocaleString("pt-BR");

      const initialSheet =
        workbook.SheetNames.find(
          (name) => normalizeText(name) === "EBF"
        ) || workbook.SheetNames[0];

      sheetSelect.value = initialSheet;
      searchInput.value = "";
      onlyAlertsCheck.checked = false;

      populateDateFilters(initialSheet);
      renderDashboard();

      const totalRows = Object.values(state.sheets).reduce(
        (sum, rows) => sum + rows.length,
        0
      );

      setStatus(
        `${file.name} • ${workbook.SheetNames.length} abas • ${totalRows} registros carregados`
      );

    } catch (error) {
      console.error(error);

      setStatus(
        `Erro ao importar: ${error.message || "arquivo inválido ou estrutura não reconhecida."}`,
        true
      );
    }
  };

  reader.readAsArrayBuffer(file);
}

function formatMonthLabel(ym) {
  const [year, month] = String(ym).split("-");

  const names = [
    "Jan", "Fev", "Mar", "Abr",
    "Mai", "Jun", "Jul", "Ago",
    "Set", "Out", "Nov", "Dez"
  ];

  return month && year
    ? `${names[Number(month) - 1] || month}/${year}`
    : ym;
}

function populateDateFilters(sheetName) {
  const rows = state.sheets[sheetName] || [];

  const years = [
    ...new Set(rows.map((row) => row._ano))
  ].sort();

  yearFilter.innerHTML =
    '<option value="ALL">Ano: Todos</option>';

  years.forEach((year) => {
    const option = document.createElement("option");

    option.value = year;

    option.textContent =
      year === "SEM_DATA"
        ? "Ano: Sem data"
        : `Ano: ${year}`;

    yearFilter.appendChild(option);
  });

  yearFilter.value = "ALL";

  populateMonthFilter(sheetName, "ALL");
}

function populateMonthFilter(sheetName, selectedYear) {
  const rows = (state.sheets[sheetName] || []).filter(
    (row) =>
      selectedYear === "ALL" ||
      row._ano === selectedYear
  );

  const months = [
    ...new Set(rows.map((row) => row._ym))
  ].sort();

  monthFilter.innerHTML =
    '<option value="ALL">Mês: Todos</option>';

  months.forEach((ym) => {
    const option = document.createElement("option");

    option.value = ym;

    option.textContent =
      ym === "SEM_DATA"
        ? "Mês: Sem data"
        : `Mês: ${formatMonthLabel(ym)}`;

    monthFilter.appendChild(option);
  });

  monthFilter.value = "ALL";
}

function applyVisualScale(values, scaleMode) {
  if (scaleMode !== "cap_p90" || values.length < 3) {
    return values;
  }

  const positives = values
    .filter((value) => value > 0)
    .sort((a, b) => a - b);

  if (positives.length < 3) return values;

  const cap = positives[
    Math.floor((positives.length - 1) * 0.9)
  ];

  return values.map((value) =>
    value > cap ? cap : value
  );
}

function buildChartConfig(mode, rows, totalColumn) {
  if (mode === "month_bar" || mode === "month_line") {
    const grouped = {};

    rows.forEach((row) => {
      const key = row._ym || "SEM_DATA";

      grouped[key] =
        (grouped[key] || 0) +
        (totalColumn ? parseNumber(row[totalColumn]) : 1);
    });

    const keys = Object.keys(grouped).sort();

    return {
      title: totalColumn
        ? "Valor recebido por mês"
        : "Registros por mês",

      type: mode === "month_line" ? "line" : "bar",

      horizontal: false,

      labels: keys.map((key) =>
        key === "SEM_DATA"
          ? "Sem data"
          : formatMonthLabel(key)
      ),

      values: keys.map((key) => grouped[key])
    };
  }

  if (mode === "supplier_bar") {
    const supplierColumn = findColumn(rows, [
      "Fornecedor",
      "FORNECEDOR",
      "EMPRESA",
      "RAZÃO SOCIAL"
    ]);

    const grouped = {};

    rows.forEach((row) => {
      const name = supplierColumn
        ? normalizeText(row[supplierColumn]) || "NÃO INFORMADO"
        : "NÃO INFORMADO";

      grouped[name] =
        (grouped[name] || 0) +
        (totalColumn ? parseNumber(row[totalColumn]) : 1);
    });

    const top = Object.entries(grouped)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 8);

    return {
      title: totalColumn
        ? "Top fornecedores por valor"
        : "Top fornecedores por quantidade",

      type: "bar",
      horizontal: true,

      labels: top.map((item) => item[0]),
      values: top.map((item) => item[1])
    };
  }

  const categoryColumn = findColumn(rows, [
    "TIPO DE DIVERGÊNCIA",
    "TIPO DIVERGENCIA",
    "Conferido Por",
    "VISTO CONFERÊNCIA",
    "Status",
    "UN_Medida",
    "UN"
  ]);

  const grouped = {};

  rows.forEach((row) => {
    const category =
      normalizeText(row._manualDiv) ||
      (categoryColumn
        ? normalizeText(row[categoryColumn])
        : "") ||
      "SEM CATEGORIA";

    grouped[category] =
      (grouped[category] || 0) + 1;
  });

  const top = Object.entries(grouped)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 8);

  return {
    title: categoryColumn
      ? `Distribuição por ${categoryColumn}`
      : "Distribuição por categoria",

    type: mode === "category_doughnut"
      ? "doughnut"
      : "bar",

    horizontal: false,

    labels: top.map((item) => item[0]),
    values: top.map((item) => item[1])
  };
}
function renderChart(
  canvasId,
  mode,
  scaleMode,
  titleId,
  rows,
  totalColumn,
  stateKey
) {
  const titleElement = $(titleId);
  const canvas = $(canvasId);

  if (!canvas || !window.Chart) return;

  const config = buildChartConfig(
    mode,
    rows,
    totalColumn
  );

  const visualValues = applyVisualScale(
    config.values,
    scaleMode
  );

  titleElement.textContent =
    config.title +
    (scaleMode === "cap_p90"
      ? " • escala ajustada"
      : "");

  if (state[stateKey]) {
    state[stateKey].destroy();
  }

  const colors = [
    "#38bdf8",
    "#10b981",
    "#f59e0b",
    "#818cf8",
    "#ec4899",
    "#14b8a6",
    "#fb7185",
    "#64748b"
  ];

  const doughnut = config.type === "doughnut";

  state[stateKey] = new Chart(canvas, {
    type: config.type,

    data: {
      labels: config.labels,

      datasets: [{
        label: config.title,
        data: visualValues,

        backgroundColor: doughnut
          ? colors
          : "rgba(56,189,248,.85)",

        borderColor: config.type === "line"
          ? "#38bdf8"
          : "#11192b",

        borderWidth: config.type === "line"
          ? 2
          : doughnut
            ? 1
            : 0,

        borderRadius: config.type === "bar" ? 6 : 0,

        pointRadius: config.type === "line" ? 3 : 0,

        tension: 0.3,
        fill: false
      }]
    },

    options: {
      responsive: true,
      maintainAspectRatio: false,

      indexAxis: config.horizontal ? "y" : "x",

      plugins: {
        legend: {
          display: doughnut,
          position: "right",

          labels: {
            color: "#e2e8f0",
            boxWidth: 11,
            padding: 10
          }
        },

        tooltip: {
          callbacks: {
            label(context) {
              const actual =
                config.values[context.dataIndex] ?? 0;

              return totalColumn
                ? formatBRL(actual)
                : actual.toLocaleString("pt-BR");
            }
          }
        }
      },

      scales: doughnut
        ? {}
        : {
            x: {
              ticks: {
                color: "#94a3b8",
                maxRotation: 30
              },

              grid: {
                color: config.horizontal
                  ? "rgba(148,163,184,.1)"
                  : "transparent"
              }
            },

            y: {
              beginAtZero: true,

              ticks: {
                color: "#94a3b8",

                callback(value) {
                  if (config.horizontal || !totalColumn) {
                    return value;
                  }

                  if (value >= 1000000) {
                    return `R$ ${(value / 1000000).toFixed(1)} mi`;
                  }

                  if (value >= 1000) {
                    return `R$ ${(value / 1000).toFixed(0)} mil`;
                  }

                  return `R$ ${value}`;
                }
              },

              grid: {
                color: "rgba(148,163,184,.1)"
              }
            }
          }
    }
  });
}

function renderDashboard() {
  const sheetName = sheetSelect.value;

  if (!sheetName || !state.sheets[sheetName]) {
    return;
  }

  state.currentSheet = sheetName;

  const selectedYear = yearFilter.value;
  const selectedMonth = monthFilter.value;

  const query = searchInput.value
    .trim()
    .toLocaleLowerCase("pt-BR");

  const onlyAlerts = onlyAlertsCheck.checked;

  const filtered = state.sheets[sheetName].filter((row) => {
    if (
      selectedYear !== "ALL" &&
      row._ano !== selectedYear
    ) {
      return false;
    }

    if (
      selectedMonth !== "ALL" &&
      row._ym !== selectedMonth
    ) {
      return false;
    }

    const alertText = getRowAlertText(row);

    if (onlyAlerts && !alertText) {
      return false;
    }

    if (query) {
      const searchable = Object.entries(row)
        .filter(([key]) => !key.startsWith("_"))
        .some(([, value]) =>
          String(value).toLocaleLowerCase("pt-BR").includes(query)
        );

      if (
        !searchable &&
        !alertText.toLocaleLowerCase("pt-BR").includes(query)
      ) {
        return false;
      }
    }

    return true;
  });

  state.filteredRows = filtered;

  const totalColumn = findColumn(
    filtered.length
      ? filtered
      : state.sheets[sheetName],
    [
      "Vlr_Total",
      "VLR_TOTAL",
      "VL C/ IPI",
      "VALOR TOTAL",
      "TOTAL"
    ]
  );

  const total = totalColumn
    ? filtered.reduce(
        (sum, row) => sum + parseNumber(row[totalColumn]),
        0
      )
    : 0;

  const alerts = filtered.filter(
    (row) => Boolean(getRowAlertText(row))
  ).length;

  $("kpiRows").textContent =
    filtered.length.toLocaleString("pt-BR");

  $("kpiTotal").textContent = formatBRL(total);

  $("kpiAlerts").textContent =
    alerts.toLocaleString("pt-BR");

  renderChart(
    "chart1",
    chart1Mode.value,
    chart1Scale.value,
    "chart1Title",
    filtered,
    totalColumn,
    "chart1"
  );

  renderChart(
    "chart2",
    chart2Mode.value,
    chart2Scale.value,
    "chart2Title",
    filtered,
    totalColumn,
    "chart2"
  );

  renderTable(filtered);
}

function renderTable(rows) {
  const container = $("tableContainer");
  const note = $("tableCountNote");

  if (!rows.length) {
    note.textContent = "0 linhas";

    container.innerHTML =
      '<div class="empty-state">' +
      '<p>Nenhum registro encontrado.</p>' +
      '<span>Altere os filtros ou importe outra planilha.</span>' +
      '</div>';

    return;
  }

  const limit = 500;
  const visibleRows = rows.slice(0, limit);

  note.textContent =
    rows.length > limit
      ? `${limit} de ${rows.length} linhas`
      : `${rows.length} linhas`;

  const headers = Object.keys(visibleRows[0])
    .filter((key) => !key.startsWith("_"));

  let html = "<table><thead><tr><th>Divergência / Ação</th>";

  headers.forEach((header) => {
    html += `<th>${escapeHtml(header)}</th>`;
  });

  html += "</tr></thead><tbody>";

  visibleRows.forEach((row) => {
    const alert = getRowAlertText(row);

    html += `<tr class="${alert ? "row-alert" : ""}">`;
    html += "<td>";

    if (alert) {
      html +=
        `<span class="badge-alert">${escapeHtml(alert)}</span><br>`;
    }

    html +=
      `<button type="button" class="btn-row-div" ` +
      `data-rowid="${escapeHtml(row._rowId)}">` +
      `${row._manualDiv ? "Editar" : "+ Divergência"}` +
      "</button>";

    html += "</td>";

    headers.forEach((header) => {
      html += `<td>${escapeHtml(row[header])}</td>`;
    });

    html += "</tr>";
  });

  html += "</tbody></table>";

  container.innerHTML = html;

  container.querySelectorAll(".btn-row-div").forEach((button) => {
    button.addEventListener("click", () => {
      openDivModal(button.dataset.rowid);
    });
  });
}

function findRowById(rowId) {
  const sheet = state.currentSheet;

  return sheet && state.sheets[sheet]
    ? state.sheets[sheet].find(
        (row) => row._rowId === rowId
      )
    : null;
}
function openDivModal(rowId) {
  const row = findRowById(rowId);

  if (!row) return;

  state.editingRowId = rowId;

  const invoice =
    row["N° Nota Fiscal"] ||
    row["NF"] ||
    row["NOTA FISCAL"];

  const code =
    row["Código"] ||
    row["CÓDIGO"] ||
    row["Cód EBF"];

  const supplier =
    row["Fornecedor"] ||
    row["FORNECEDOR"] ||
    row["EMPRESA"];

  const details = [
    invoice ? `NF: ${invoice}` : "",
    code ? `Código: ${code}` : "",
    supplier || ""
  ].filter(Boolean).join(" • ");

  divModalContext.textContent =
    details || `Aba: ${state.currentSheet}`;

  const preset = [...divTypeSelect.options]
    .map((option) => option.value);

  if (row._manualDiv && preset.includes(row._manualDiv)) {
    divTypeSelect.value = row._manualDiv;
    customDivInput.value = "";
    customDivBox.classList.add("hidden");

  } else if (row._manualDiv) {
    divTypeSelect.value = "OUTRA";
    customDivInput.value = row._manualDiv;
    customDivBox.classList.remove("hidden");

  } else {
    divTypeSelect.value = "MARGEM DE PREÇO";
    customDivInput.value = "";
    customDivBox.classList.add("hidden");
  }

  divObsInput.value = row._manualObs || "";

  divModal.classList.remove("hidden");
}

function closeDivModal() {
  state.editingRowId = null;
  divModal.classList.add("hidden");
}

function handleSaveDiv(event) {
  event.preventDefault();

  const row = findRowById(state.editingRowId);

  if (!row) return;

  let type = divTypeSelect.value;

  if (type === "OUTRA") {
    type = customDivInput.value.trim().toUpperCase();

    if (!type) {
      customDivInput.focus();

      customDivInput.setCustomValidity(
        "Informe o tipo de divergência."
      );

      customDivInput.reportValidity();
      return;
    }
  }

  customDivInput.setCustomValidity("");

  row._manualDiv = type;
  row._manualObs = divObsInput.value.trim();

  closeDivModal();
  renderDashboard();

  setStatus(
    "Divergência registrada nesta sessão. Exporte os dados para guardar as alterações."
  );
}

function handleClearDiv() {
  const row = findRowById(state.editingRowId);

  if (!row) return;

  row._manualDiv = "";
  row._manualObs = "";

  closeDivModal();
  renderDashboard();

  setStatus("Divergência removida desta linha.");
}

function exportFilteredCsv() {
  if (!state.filteredRows.length) {
    setStatus("Não há registros para exportar.", true);
    return;
  }

  const rows = state.filteredRows;

  const headers = Object.keys(rows[0])
    .filter((key) => !key.startsWith("_"));

  const exportHeaders = [
    ...headers,
    "DIVERGÊNCIA MANUAL",
    "OBSERVAÇÃO",
    "ALERTAS AUTOMÁTICOS"
  ];

  const csvCell = (value) =>
    `"${String(value ?? "").replace(/"/g, '""')}"`;

  const lines = [
    exportHeaders.map(csvCell).join(";"),

    ...rows.map((row) => [
      ...headers.map((header) => row[header]),
      row._manualDiv,
      row._manualObs,
      row._autoAlerts
    ].map(csvCell).join(";"))
  ];

  const blob = new Blob(
    ["\uFEFF" + lines.join("\r\n")],
    {
      type: "text/csv;charset=utf-8;"
    }
  );

  const url = URL.createObjectURL(blob);

  const link = document.createElement("a");

  link.href = url;

  link.download =
    `recebimento_${state.currentSheet || "dados"}_` +
    `${new Date().toISOString().slice(0, 10)}.csv`;

  document.body.appendChild(link);

  link.click();

  link.remove();

  URL.revokeObjectURL(url);

  setStatus("Arquivo CSV exportado com sucesso.");
}

/* EVENTOS */

fileInput.addEventListener(
  "change",
  handleFileUpload
);

sheetSelect.addEventListener("change", () => {
  populateDateFilters(sheetSelect.value);
  renderDashboard();
});

yearFilter.addEventListener("change", () => {
  populateMonthFilter(
    sheetSelect.value,
    yearFilter.value
  );

  renderDashboard();
});

monthFilter.addEventListener(
  "change",
  renderDashboard
);

searchInput.addEventListener(
  "input",
  renderDashboard
);

onlyAlertsCheck.addEventListener(
  "change",
  renderDashboard
);

exportCsvBtn.addEventListener(
  "click",
  exportFilteredCsv
);

[
  chart1Mode,
  chart1Scale,
  chart2Mode,
  chart2Scale
].forEach((element) => {
  element.addEventListener(
    "change",
    renderDashboard
  );
});

closeModalBtn.addEventListener(
  "click",
  closeDivModal
);

divModal.addEventListener("click", (event) => {
  if (event.target === divModal) {
    closeDivModal();
  }
});

divTypeSelect.addEventListener("change", () => {
  const custom = divTypeSelect.value === "OUTRA";

  customDivBox.classList.toggle(
    "hidden",
    !custom
  );

  if (custom) {
    customDivInput.focus();
  }
});

divForm.addEventListener(
  "submit",
  handleSaveDiv
);

clearDivBtn.addEventListener(
  "click",
  handleClearDiv
);

document.addEventListener("keydown", (event) => {
  if (
    event.key === "Escape" &&
    !divModal.classList.contains("hidden")
  ) {
    closeDivModal();
  }
});
