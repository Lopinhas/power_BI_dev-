"use strict";
(() => {
  const $ = (id) => document.getElementById(id);
  const state = {
    sheets: {},
    current: "",
    rows: [],
    filtered: [],
    editing: null,
    charts: { one: null, two: null },
  };
  const money = (n) =>
    Number(n || 0).toLocaleString("pt-BR", {
      style: "currency",
      currency: "BRL",
    });
  const norm = (v) =>
    String(v ?? "")
      .trim()
      .replace(/\s+/g, " ")
      .toUpperCase();
  const esc = (v) =>
    String(v ?? "").replace(
      /[&<>"']/g,
      (c) =>
        ({
          "&": "&amp;",
          "<": "&lt;",
          ">": "&gt;",
          '"': "&quot;",
          "'": "&#39;",
        }[c])
    );
  function status(msg, error = false) {
    $("statusText").textContent = msg;
    $("statusText").style.color = error ? "#fca5a5" : "";
  }
  function num(v) {
    if (typeof v === "number") return Number.isFinite(v) ? v : 0;
    let s = String(v ?? "")
      .trim()
      .replace(/\s/g, "")
      .replace(/[R$]/gi, "");
    if (!s) return 0;
    if (s.includes(",") && s.includes("."))
      s = s.replace(/\./g, "").replace(",", ".");
    else if (s.includes(",")) s = s.replace(",", ".");
    const n = Number(s.replace(/[^\d.-]/g, ""));
    return Number.isFinite(n) ? n : 0;
  }
  function findKey(row, candidates) {
    const keys = Object.keys(row || {});
    for (const c of candidates) {
      const k = keys.find((x) => norm(x) === norm(c));
      if (k) return k;
    }
    return null;
  }
  function dateInfo(row) {
    const key =
      findKey(row, [
        "Data Entrada",
        "DT_REC",
        "DATA DO RECEBIMENTO",
        "DATA EMISSÃO",
        "DATA EMISSAO",
        "DATA",
        "DT_ENTRADA",
      ]) || Object.keys(row).find((k) => /DATA|DT[_ ]/i.test(k));
    const v = key ? row[key] : "";
    if (v instanceof Date && !isNaN(v))
      return {
        year: String(v.getFullYear()),
        ym: `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, "0")}`,
      };
    if (typeof v === "number" && window.XLSX?.SSF) {
      const d = XLSX.SSF.parse_date_code(v);
      if (d?.y && d?.m)
        return {
          year: String(d.y),
          ym: `${d.y}-${String(d.m).padStart(2, "0")}`,
        };
    }
    const s = String(v ?? "").trim();
    let m = s.match(/^(\d{4})[-/](\d{1,2})/);
    if (m) return { year: m[1], ym: `${m[1]}-${m[2].padStart(2, "0")}` };
    m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
    if (m) return { year: m[3], ym: `${m[3]}-${m[2].padStart(2, "0")}` };
    return { year: "SEM_DATA", ym: "SEM_DATA" };
  }
  function alertText(r) {
    return [
      r._manualDiv
        ? r._manualObs
          ? `${r._manualDiv} (${r._manualObs})`
          : r._manualDiv
        : "",
      r._autoAlerts || "",
    ]
      .filter(Boolean)
      .join(" | ");
  }
  function prepareRows(sheet, raw) {
    return raw.map((source, i) => {
      const row = {};
      Object.keys(source).forEach(
        (k) =>
          (row[String(k).trim()] =
            source[k] instanceof Date
              ? source[k].toLocaleDateString("pt-BR")
              : source[k])
      );
      const d = dateInfo(source),
        alerts = [];
      const unit = findKey(row, [
        "Vlr_Unt",
        "VL UNIT",
        "VALOR UNITÁRIO",
        "VALOR UNITARIO",
      ]);
      const qty = findKey(row, [
        "Qty_Recebido",
        "QTY_RECEBIDO",
        "QUANTIDADE",
        "QTD",
      ]);
      const total = findKey(row, [
        "Vlr_Total",
        "VLR_TOTAL",
        "VL C/ IPI",
        "VALOR TOTAL",
        "TOTAL",
      ]);
      if (
        unit &&
        qty &&
        total &&
        num(row[unit]) > 0 &&
        num(row[qty]) > 0 &&
        Math.abs(num(row[unit]) * num(row[qty]) - num(row[total])) > 0.05
      )
        alerts.push("Diferença no cálculo do total");
      if (norm(sheet) === "DIV" && !norm(row.PRODUTO || row.Produto))
        alerts.push("Produto não informado");
      return {
        ...row,
        _id: `${sheet}_${i}`,
        _year: d.year,
        _ym: d.ym,
        _autoAlerts: alerts.join(" | "),
        _manualDiv: "",
        _manualObs: "",
      };
    });
  }
  function handleFile(file) {
    if (!file) return;
    const ext = file.name.split(".").pop().toLowerCase();
    if (!["xlsx", "xls", "xlsm", "csv"].includes(ext)) {
      status("Formato inválido. Use XLSX, XLS, XLSM ou CSV.", true);
      return;
    }
    if (!window.XLSX) {
      status(
        "A biblioteca Excel não carregou. Confira a internet e recarregue a página.",
        true
      );
      return;
    }
    status(`Lendo ${file.name}...`);
    const reader = new FileReader();
    reader.onerror = () =>
      status("O navegador não conseguiu ler o arquivo. Tente novamente.", true);
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), {
          type: "array",
          cellDates: true,
        });
        if (!wb.SheetNames.length)
          throw new Error("Não encontrei abas na planilha.");
        const raw = {};
        wb.SheetNames.forEach((name) => {
          raw[name] = XLSX.utils.sheet_to_json(wb.Sheets[name], {
            defval: "",
            raw: true,
            blankrows: false,
          });
        });
        state.sheets = {};
        wb.SheetNames.forEach(
          (name) => (state.sheets[name] = prepareRows(name, raw[name]))
        );
        $("sheetSelect").innerHTML = wb.SheetNames.map(
          (n) =>
            `<option value="${esc(n)}">${esc(n)} (${ state.sheets[n].length })</option>`
        ).join("");
        [
          "sheetSelect",
          "yearFilter",
          "monthFilter",
          "searchInput",
          "alertsOnly",
          "exportBtn",
          "resetBtn",
        ].forEach((id) => ($(id).disabled = false));
        $("kpiSheets").textContent = wb.SheetNames.length;
        state.current =
          wb.SheetNames.find((n) => norm(n) === "EBF") || wb.SheetNames[0];
        $("sheetSelect").value = state.current;
        $("searchInput").value = "";
        $("alertsOnly").checked = false;
        fillDates();
        render();
        const count = Object.values(state.sheets).reduce(
          (a, b) => a + b.length,
          0
        );
        status(
          `${file.name}: ${wb.SheetNames.length} abas e ${count.toLocaleString( "pt-BR" )} registros carregados.`
        );
      } catch (err) {
        console.error(err);
        status(`Erro ao importar: ${err.message || "arquivo inválido."}`, true);
      }
    };
    reader.readAsArrayBuffer(file);
  }
  function monthLabel(ym) {
    if (ym === "SEM_DATA") return "Sem data";
    const [y, m] = ym.split("-");
    return `${ [ "Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez", ][Number(m) - 1] || m }/${y}`;
  }
  function fillDates() {
    const rows = state.sheets[state.current] || [];
    const years = [...new Set(rows.map((r) => r._year))].sort();
    $("yearFilter").innerHTML =
      '<option value="ALL">Todos os anos</option>' +
      years
        .map(
          (y) =>
            `<option value="${esc(y)}">${ y === "SEM_DATA" ? "Sem data" : y }</option>`
        )
        .join("");
    fillMonths();
  }
  function fillMonths() {
    const year = $("yearFilter").value || "ALL";
    const rows = (state.sheets[state.current] || []).filter(
      (r) => year === "ALL" || r._year === year
    );
    const months = [...new Set(rows.map((r) => r._ym))].sort();
    $("monthFilter").innerHTML =
      '<option value="ALL">Todos os meses</option>' +
      months
        .map((m) => `<option value="${esc(m)}">${monthLabel(m)}</option>`)
        .join("");
  }
  function getTotalKey(rows) {
    const sample = rows[0] || state.rows[0] || {};
    return findKey(sample, [
      "Vlr_Total",
      "VLR_TOTAL",
      "VL C/ IPI",
      "VALOR TOTAL",
      "TOTAL",
    ]);
  }
  function render() {
    const all = state.sheets[state.current] || [];
    const year = $("yearFilter").value || "ALL",
      month = $("monthFilter").value || "ALL",
      q = $("searchInput").value.trim().toLowerCase(),
      only = $("alertsOnly").checked;
    const rows = all.filter((r) => {
      if (year !== "ALL" && r._year !== year) return false;
      if (month !== "ALL" && r._ym !== month) return false;
      const a = alertText(r);
      if (only && !a) return false;
      if (
        q &&
        !Object.entries(r).some(
          ([k, v]) =>
            !k.startsWith("_") &&
            String(v ?? "")
              .toLowerCase()
              .includes(q)
        ) &&
        !a.toLowerCase().includes(q)
      )
        return false;
      return true;
    });
    state.rows = all;
    state.filtered = rows;
    const totalKey = getTotalKey(all),
      sum = totalKey ? rows.reduce((s, r) => s + num(r[totalKey]), 0) : 0;
    $("kpiRows").textContent = rows.length.toLocaleString("pt-BR");
    $("kpiTotal").textContent = money(sum);
    $("kpiAlerts").textContent = rows
      .filter((r) => !!alertText(r))
      .length.toLocaleString("pt-BR");
    $("tableNote").textContent = `${rows.length.toLocaleString( "pt-BR" )} registros${rows.length > 500 ? " — exibindo os primeiros 500" : ""}`;
    drawChart("one", $("chart1"), $("chart1Mode").value, rows, totalKey);
    drawChart("two", $("chart2"), $("chart2Mode").value, rows, totalKey);
    drawTable(rows);
  }
  function aggregate(rows, mode, totalKey) {
    const map = {};
    rows.forEach((r) => {
      let key;
      if (mode === "month") key = r._ym || "SEM_DATA";
      else if (mode === "supplier")
        key =
          norm(
            r[
              findKey(r, [
                "Fornecedor",
                "FORNECEDOR",
                "EMPRESA",
                "RAZÃO SOCIAL",
              ])
            ]
          ) || "NÃO INFORMADO";
      else
        key =
          norm(
            r._manualDiv ||
              r[
                findKey(r, [
                  "Status",
                  "Conferido Por",
                  "VISTO CONFERÊNCIA",
                  "TIPO DE DIVERGÊNCIA",
                  "UN_Medida",
                  "UN",
                ])
              ]
          ) || "SEM CATEGORIA";
      map[key] =
        (map[key] || 0) +
        (mode === "month" || mode === "supplier"
          ? totalKey
            ? num(r[totalKey])
            : 1
          : 1);
    });
    return Object.entries(map)
      .sort((a, b) => b[1] - a[1])
      .slice(0, mode === "supplier" ? 10 : 14);
  }
  function drawChart(key, canvas, mode, rows, totalKey) {
    if (!window.Chart || !canvas) return;
    if (state.charts[key]) state.charts[key].destroy();
    const entries = aggregate(rows, mode, totalKey),
      isMonth = mode === "month",
      isDoughnut = mode === "category";
    state.charts[key] = new Chart(canvas, {
      type: isDoughnut ? "doughnut" : mode === "month" ? "line" : "bar",
      data: {
        labels: entries.map((x) => (isMonth ? monthLabel(x[0]) : x[0])),
        datasets: [
          {
            label:
              totalKey && (mode === "month" || mode === "supplier")
                ? "Valor (R$)"
                : "Registros",
            data: entries.map((x) => x[1]),
            backgroundColor: isDoughnut
              ? [
                  "#38bdf8",
                  "#34d399",
                  "#fbbf24",
                  "#818cf8",
                  "#f472b6",
                  "#2dd4bf",
                  "#fb7185",
                  "#94a3b8",
                ]
              : "#38bdf8",
            borderColor: "#38bdf8",
            borderWidth: isDoughnut ? 1 : 2,
            tension: 0.3,
            fill: false,
            borderRadius: mode === "supplier" ? 5 : 0,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        indexAxis: mode === "supplier" ? "y" : "x",
        plugins: {
          legend: { display: isDoughnut, labels: { color: "#dbeafe" } },
          tooltip: {
            callbacks: {
              label: (c) =>
                totalKey && (mode === "month" || mode === "supplier")
                  ? money(c.raw)
                  : `${c.raw} registros`,
            },
          },
        },
        scales: isDoughnut
          ? {}
          : {
              x: { ticks: { color: "#a9bad0" }, grid: { color: "#26364d" } },
              y: {
                beginAtZero: true,
                ticks: { color: "#a9bad0" },
                grid: { color: "#26364d" },
              },
            },
      },
    });
  }
  function drawTable(rows) {
    const box = $("tableContainer");
    if (!rows.length) {
      box.innerHTML =
        '<div class="empty">Nenhum registro encontrado para esses filtros.</div>';
      return;
    }
    const visible = rows.slice(0, 500),
      headers = Object.keys(visible[0]).filter((k) => !k.startsWith("_"));
    let html =
      "<table><thead><tr><th>Alerta / Ação</th>" +
      headers.map((h) => `<th>${esc(h)}</th>`).join("") +
      "</tr></thead><tbody>";
    visible.forEach((r) => {
      const alert = alertText(r);
      html += `<tr class="${alert ? "alert-row" : ""}"><td>${ alert ? `<span class="alert-tag">${esc(alert)}</span><br>` : "" }<button class="row-btn" data-id="${esc(r._id)}">${ r._manualDiv ? "Editar" : "＋ Divergência" }</button></td>${headers .map( (h) => `<td>${esc( r[h] instanceof Date ? r[h].toLocaleDateString("pt-BR") : r[h] )}</td>` ) .join("")}</tr>`;
    });
    box.innerHTML = html;
    box
      .querySelectorAll("[data-id]")
      .forEach((b) =>
        b.addEventListener("click", () => openModal(b.dataset.id))
      );
  }
  function openModal(id) {
    const row = state.rows.find((r) => r._id === id);
    if (!row) return;
    state.editing = id;
    const ref = [
      row[findKey(row, ["NF", "N° Nota Fiscal", "NOTA FISCAL"])],
      row[findKey(row, ["Código", "CÓDIGO", "Cód EBF"])],
      row[findKey(row, ["Fornecedor", "FORNECEDOR"])],
    ]
      .filter(Boolean)
      .join(" • ");
    $("modalContext").textContent = ref || `Aba: ${state.current}`;
    const presets = [...$("divType").options].map((o) => o.value);
    if (row._manualDiv && presets.includes(row._manualDiv)) {
      $("divType").value = row._manualDiv;
      $("customType").value = "";
    } else if (row._manualDiv) {
      $("divType").value = "OUTRA";
      $("customType").value = row._manualDiv;
    } else {
      $("divType").value = "MARGEM DE PREÇO";
      $("customType").value = "";
    }
    $("customWrap").classList.toggle("hidden", $("divType").value !== "OUTRA");
    $("observation").value = row._manualObs || "";
    $("modal").classList.remove("hidden");
  }
  function closeModal() {
    $("modal").classList.add("hidden");
    state.editing = null;
  }
  $("divType").addEventListener("change", () =>
    $("customWrap").classList.toggle("hidden", $("divType").value !== "OUTRA")
  );
  $("divForm").addEventListener("submit", (e) => {
    e.preventDefault();
    const row = state.rows.find((r) => r._id === state.editing);
    if (!row) return;
    let type = $("divType").value;
    if (type === "OUTRA") type = $("customType").value.trim().toUpperCase();
    if (!type) {
      $("customType").focus();
      $("customType").setCustomValidity("Informe o tipo.");
      $("customType").reportValidity();
      return;
    }
    $("customType").setCustomValidity("");
    row._manualDiv = type;
    row._manualObs = $("observation").value.trim();
    closeModal();
    render();
    status("Divergência registrada. Exporte o CSV para guardar as alterações.");
  });
  $("clearDiv").addEventListener("click", () => {
    const r = state.rows.find((x) => x._id === state.editing);
    if (r) {
      r._manualDiv = "";
      r._manualObs = "";
    }
    closeModal();
    render();
    status("Divergência removida.");
  });
  $("closeModal").addEventListener("click", closeModal);
  $("modal").addEventListener("click", (e) => {
    if (e.target === $("modal")) closeModal();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeModal();
  });
  function exportCsv() {
    const rows = state.filtered;
    if (!rows.length) {
      status("Não há registros para exportar.", true);
      return;
    }
    const headers = Object.keys(rows[0]).filter((k) => !k.startsWith("_"));
    const all = [
      ...headers,
      "DIVERGÊNCIA MANUAL",
      "OBSERVAÇÃO",
      "ALERTAS AUTOMÁTICOS",
    ];
    const cell = (v) => '"' + String(v ?? "").replace(/"/g, '""') + '"';
    const csv = [
      all.map(cell).join(";"),
      ...rows.map((r) =>
        [...headers.map((h) => r[h]), r._manualDiv, r._manualObs, r._autoAlerts]
          .map(cell)
          .join(";")
      ),
    ].join("\r\n");
    const url = URL.createObjectURL(
      new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8" })
    );
    const a = document.createElement("a");
    a.href = url;
    a.download = `recebimento_${state.current || "dados"}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    status("CSV exportado.");
  }
  $("fileInput").addEventListener("change", (e) => {
    handleFile(e.target.files[0]);
    e.target.value = "";
  });
  $("sheetSelect").addEventListener("change", () => {
    state.current = $("sheetSelect").value;
    fillDates();
    render();
  });
  $("yearFilter").addEventListener("change", () => {
    fillMonths();
    render();
  });
  [
    "monthFilter",
    "searchInput",
    "alertsOnly",
    "chart1Mode",
    "chart2Mode",
  ].forEach((id) =>
    $(id).addEventListener(id === "searchInput" ? "input" : "change", render)
  );
  $("exportBtn").addEventListener("click", exportCsv);
  $("resetBtn").addEventListener("click", () => {
    state.sheets = {};
    state.current = "";
    state.rows = [];
    state.filtered = [];
    Object.values(state.charts).forEach((c) => c?.destroy());
    state.charts = { one: null, two: null };
    [
      "sheetSelect",
      "yearFilter",
      "monthFilter",
      "searchInput",
      "alertsOnly",
      "exportBtn",
      "resetBtn",
    ].forEach((id) => ($(id).disabled = true));
    $("sheetSelect").innerHTML = '<option value="">Nenhuma</option>';
    $("yearFilter").innerHTML = '<option value="ALL">Todos</option>';
    $("monthFilter").innerHTML = '<option value="ALL">Todos</option>';
    $("kpiSheets").textContent =
      $("kpiRows").textContent =
      $("kpiAlerts").textContent =
        "0";
    $("kpiTotal").textContent = money(0);
    $("tableContainer").innerHTML =
      '<div class="empty">Importe um arquivo .xlsx, .xls ou .csv.</div>';
    $("tableNote").textContent = "Nenhuma planilha carregada.";
    status("Dados limpos.");
  });
})();
