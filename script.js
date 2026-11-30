/* Navegación sin recargas y vistas del presupuesto, indicadores e ingresos */
(() => {
  "use strict";

  const BUDGETS = {
    budget: {
      title: "Presupuesto 2027",
      eyebrow: "PLANIFICACIÓN ANUAL",
      subtitle: "Libro proyectado",
      workbookUrl: "PRESUPUESTO  PROYECTADO 2027.xlsx",
      sheetName: "PPTO 2023 BASE 2022",
      displayColumns: [0, 25, 26, 27]
    },
    "budget-2026": {
      title: "Presupuesto 2026",
      eyebrow: "CIERRE ANUAL",
      subtitle: "Libro ejecutado",
      workbookUrl: "PRESUPUESTO EJECUTADO 2026.xlsx",
      sheetName: "PPTO 2023 BASE 2022",
      displayColumns: [0, 39, 40, 41],
      headerMarker: "% CUMPLIMIENTO"
    }
  };
  const VIEWS = {
    indicators: {
      eyebrow: "DESEMPEÑO FINANCIERO",
      title: "Indicadores",
      subtitle: "Indicadores clave para el seguimiento del cierre.",
      image: "imagnes/indicadores.png",
      alt: "Indicadores financieros"
    }
  };

  const VOLUMETRY_ROWS = [
    ["Expedición Licencia Primera Vez Moto", "2.012", "2.828", "3.212", "2.316", "2.447", "2.352", "3.189"],
    ["Expedición Licencia Primera Vez Vehículo", "4.043", "4.915", "4.690", "2.876", "2.965", "3.536", "3.929"],
    ["Inscripción Prenda Vehículo", "314", "281", "339", "316", "454", "769", "881"],
    ["Levantamiento de Prenda Vehículo", "589", "810", "735", "838", "944", "1.027", "1.100"],
    ["Matrícula Inicial Moto", "3.938", "7.040", "6.072", "6.276", "7.047", "9.226", "10.010"],
    ["Matrícula Inicial Vehículo", "840", "1.477", "1.049", "1.258", "1.462", "1.661", "1.910"],
    ["Refrendación Licencia Conducción Moto", "360", "1.483", "5.785", "3.453", "2.967", "2.431", "9.865"],
    ["Refrendación Licencia Conducción Vehículo", "4.701", "5.749", "12.091", "13.582", "10.932", "9.132", "9.865"],
    ["Traspaso Moto", "1.600", "2.536", "2.891", "3.182", "3.881", "4.601", "5.283"],
    ["Traspaso de Vehículo", "1.345", "1.412", "1.676", "1.805", "2.302", "2.639", "3.004"]
  ];

  const DEMAND_RANKING = [
    ["1", "Refrendación Licencia Conducción Vehículo"],
    ["2", "Matrícula Inicial Moto"],
    ["3", "Expedición Licencia Primera Vez Vehículo"],
    ["4", "Traspaso Moto"],
    ["5", "Refrendación Licencia Conducción Moto"],
    ["6", "Traspaso de Vehículo"],
    ["7", "Expedición Licencia Primera Vez Moto"],
    ["8", "Matrícula Inicial Vehículo"],
    ["9", "Levantamiento de Prenda Vehículo"],
    ["10", "Inscripción Prenda Vehículo"]
  ];

  function findVolumetryRow(name) {
    const normalize = (value) => value
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .toLowerCase()
      .replace(/\bde\b/g, "")
      .replace(/[^a-z0-9]+/g, " ")
      .trim();
    const normalizedName = normalize(name);
    return VOLUMETRY_ROWS.find((item) => normalize(item[0]) === normalizedName);
  }

  const homeView = document.getElementById("homeView");
  const contentView = document.getElementById("contentView");
  const homeLink = document.getElementById("homeLink");
  const loadedBudgetRows = new Map();
  const loadingBudgetKeys = new Set();
  let activeBudget = BUDGETS.budget;
  let activeImageZoom = 1;

  /* Plantilla común de las vistas internas */
  function showContent(title, eyebrow, subtitle, body) {
    homeView.hidden = true;
    contentView.hidden = false;
    contentView.innerHTML = `
      <article class="content-card">
        <header class="view-header">
          <div class="view-title">
            <span class="eyebrow">${eyebrow}</span>
            <h1>${title}</h1>
            <p class="view-subtitle">${subtitle}</p>
          </div>
          <div class="view-actions">
            ${body.actions || ""}
            <button class="back-button" type="button" data-action="home">← Inicio</button>
          </div>
        </header>
        ${body.content}
      </article>`;
  }

  function returnHome() {
    contentView.hidden = true;
    contentView.replaceChildren();
    homeView.hidden = false;
  }

  /* Elige una anchura proporcional al contenido de cada columna, con límites legibles. */
  function getColumnWidths(rows, columnCount) {
    const widths = Array(columnCount).fill(76);
    rows.forEach((row) => {
      for (let column = 0; column < columnCount; column += 1) {
        const value = row[column] == null ? "" : String(row[column]);
        const measured = Math.min(42, Math.max(9, value.length + 2)) * 7;
        widths[column] = Math.max(widths[column], measured);
      }
    });
    return widths.map((width) => Math.min(320, width));
  }

  function renderSheet(rows, sheetName) {
    if (!rows.length || !rows.some((row) => row.some((value) => value !== ""))) {
      return '<div class="table-empty">La hoja seleccionada no contiene datos para mostrar.</div>';
    }

    const columnCount = rows.reduce((max, row) => Math.max(max, row.length), 0);
    const widths = getColumnWidths(rows, columnCount);
    const table = document.createElement("table");
    table.className = "budget-table";
    table.setAttribute("aria-label", `Contenido de la hoja ${sheetName}`);
    const colgroup = document.createElement("colgroup");
    widths.forEach((width) => {
      const col = document.createElement("col");
      col.style.width = `${width}px`;
      colgroup.append(col);
    });
    table.append(colgroup);

    const head = document.createElement("thead");
    const headerRow = document.createElement("tr");
    for (let column = 0; column < columnCount; column += 1) {
      const th = document.createElement("th");
      th.scope = "col";
      th.textContent = rows[0][column] == null ? "" : String(rows[0][column]);
      headerRow.append(th);
    }
    head.append(headerRow);
    table.append(head);

    const body = document.createElement("tbody");
    rows.slice(1).forEach((row) => {
      const tr = document.createElement("tr");
      const rowLabel = row[0] == null ? "" : String(row[0]).trim();
      if (/^total\b/i.test(rowLabel)) {
        tr.className = "total-row";
      }
      if (/^(utilidad antes de impuestos|impuesto de renta|utilidad neta)$/i.test(rowLabel)) {
        tr.classList.add("projection-highlight");
      }
      for (let column = 0; column < columnCount; column += 1) {
        const td = document.createElement("td");
        td.textContent = row[column] == null ? "" : String(row[column]);
        tr.append(td);
      }
      body.append(tr);
    });
    table.append(body);

    const viewport = document.createElement("div");
    viewport.className = "table-viewport";
    viewport.append(table);
    return viewport;
  }

  /* Algunas hojas incluyen títulos y filas vacías antes del encabezado tabular. */
  function findHeaderIndex(rows) {
    let headerIndex = 0;
    let highestCellCount = 0;
    rows.forEach((row, index) => {
      const populatedCells = row.filter((value) => value != null && String(value).trim() !== "").length;
      if (populatedCells > highestCellCount) {
        highestCellCount = populatedCells;
        headerIndex = index;
      }
    });
    return headerIndex;
  }

  function getBudgetHeaderIndex(rows, budget) {
    if (!budget.headerMarker) return findHeaderIndex(rows);
    const headerIndex = rows.findIndex((row) =>
      row.some((value) => String(value).trim() === budget.headerMarker)
    );
    if (headerIndex === -1) {
      throw new Error(`No se encontró el encabezado "${budget.headerMarker}" en la hoja "${budget.sheetName}".`);
    }
    return headerIndex;
  }

  function showWorkbookError(message) {
    const messageElement = contentView.querySelector("[data-role='sheet-message']");
    if (messageElement) {
      messageElement.hidden = false;
      messageElement.querySelector("[data-role='message-text']").textContent = message;
    }
    const status = contentView.querySelector("[data-role='sheet-status']");
    if (status) status.textContent = "No se pudo cargar el presupuesto.";
  }

  function drawBudget(rows, sourceLabel, budget = activeBudget) {
    const tableContainer = contentView.querySelector("[data-role='table-container']");
    if (!tableContainer) return;
    const tableRows = rows
      .slice(getBudgetHeaderIndex(rows, budget))
      .map((row) => budget.displayColumns.map((column) => row[column] == null ? "" : row[column]))
      .filter((row, index) => index === 0 || row.some((value) => String(value).trim() !== ""));
    tableContainer.replaceChildren(renderSheet(tableRows, budget.sheetName));
    const status = contentView.querySelector("[data-role='sheet-status']");
    const sheetName = document.createElement("span");
    sheetName.append("Hoja: ");
    const sheetNameStrong = document.createElement("strong");
    sheetNameStrong.textContent = budget.sheetName;
    sheetName.append(sheetNameStrong);
    const rowCount = document.createElement("span");
    rowCount.textContent = `${Math.max(0, tableRows.length - 1).toLocaleString("es-CO")} registros · ${sourceLabel}`;
    status.replaceChildren(sheetName, rowCount);
    const notice = contentView.querySelector("[data-role='sheet-message']");
    notice.hidden = true;
  }

  async function parseWorkbook(data, sourceLabel, budget = activeBudget) {
    if (!window.XLSX) {
      throw new Error("No se pudo cargar SheetJS. Verifica tu conexión a internet e inténtalo de nuevo.");
    }
    const workbook = window.XLSX.read(data, { type: "array", cellDates: true });
    const worksheet = workbook.Sheets[budget.sheetName];
    if (!worksheet) {
      throw new Error(`El archivo no contiene la hoja "${budget.sheetName}".`);
    }
    const rows = window.XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      raw: false,
      defval: "",
      blankrows: false
    });
    getBudgetHeaderIndex(rows, budget);
    loadedBudgetRows.set(budget, rows);
    if (activeBudget === budget) drawBudget(rows, sourceLabel, budget);
  }

  async function loadDefaultWorkbook(budget = activeBudget) {
    if (loadingBudgetKeys.has(budget)) return;
    loadingBudgetKeys.add(budget);
    const status = contentView.querySelector("[data-role='sheet-status']");
    if (activeBudget === budget && status) status.textContent = "Cargando archivo de presupuesto…";
    try {
      const response = await fetch(budget.workbookUrl);
      if (!response.ok) throw new Error(`No fue posible abrir el archivo (${response.status}).`);
      await parseWorkbook(await response.arrayBuffer(), "archivo del portal", budget);
    } catch (error) {
      if (activeBudget === budget) {
        showWorkbookError(`${error.message} Si abriste esta página directamente, inicia un servidor local o selecciona el Excel desde tu equipo.`);
      }
    } finally {
      loadingBudgetKeys.delete(budget);
    }
  }

  function showBudget(budget = BUDGETS.budget) {
    activeBudget = budget;
    showContent(
      budget.title,
      budget.eyebrow,
      `${budget.subtitle} · hoja ${budget.sheetName}`,
      {
        actions: "",
        content: `
          <div class="sheet-status" data-role="sheet-status">Preparando el presupuesto…</div>
          <div class="sheet-message" data-role="sheet-message" hidden>
            <span data-role="message-text"></span>
            <label class="file-button" for="workbookFile">Seleccionar Excel</label>
            <input class="file-input" id="workbookFile" type="file" accept=".xlsx,.xls">
          </div>
          <div data-role="table-container"><div class="table-empty">Cargando la hoja de presupuesto…</div></div>`
      }
    );
    contentView.querySelector("#workbookFile").addEventListener("change", async (event) => {
      const [file] = event.target.files;
      if (!file) return;
      try {
        await parseWorkbook(await file.arrayBuffer(), file.name, budget);
      } catch (error) {
        if (activeBudget === budget) showWorkbookError(error.message);
      }
    });
    if (loadedBudgetRows.has(budget)) drawBudget(loadedBudgetRows.get(budget), "archivo del portal", budget);
    else loadDefaultWorkbook(budget);
  }

  function showImageView(view) {
    activeImageZoom = 1;
    showContent(view.title, view.eyebrow, view.subtitle, {
      actions: `
        <div class="zoom-controls" aria-label="Controles de zoom">
          <button class="zoom-button" type="button" data-action="zoom-out" aria-label="Reducir imagen">−</button>
          <span class="zoom-value" data-role="zoom-value">100%</span>
          <button class="zoom-button" type="button" data-action="zoom-in" aria-label="Ampliar imagen">+</button>
        </div>`,
      content: `
        <div class="image-stage" data-role="image-stage">
          <img class="zoomable-image" src="${view.image}" alt="${view.alt}">
        </div>`
    });
    const image = contentView.querySelector(".zoomable-image");
    image.addEventListener("error", () => {
      const stage = contentView.querySelector("[data-role='image-stage']");
      stage.innerHTML = `
        <div class="missing-image" role="status">
          <strong>La imagen aún no está disponible</strong>
          Para mostrar esta sección, agrega el archivo <code>${view.image}</code> al proyecto.
        </div>`;
      contentView.querySelector("[data-action='zoom-in']").disabled = true;
      contentView.querySelector("[data-action='zoom-out']").disabled = true;
    }, { once: true });
  }

  function renderDataTable(headers, rows, label) {
    const table = document.createElement("table");
    table.className = "data-table";
    table.setAttribute("aria-label", label);

    const thead = document.createElement("thead");
    const headerRow = document.createElement("tr");
    headers.forEach((header) => {
      const th = document.createElement("th");
      th.scope = "col";
      th.textContent = header;
      headerRow.append(th);
    });
    thead.append(headerRow);
    table.append(thead);

    const tbody = document.createElement("tbody");
    rows.forEach((row) => {
      const tr = document.createElement("tr");
      row.forEach((value, column) => {
        const td = document.createElement("td");
        td.textContent = value;
        if (column === row.length - 1) td.className = "total-value";
        tr.append(td);
      });
      tbody.append(tr);
    });
    table.append(tbody);
    return table;
  }

  function showVolumetry() {
    showContent(
      "Volumetría / Ingresos",
      "VOLUMEN DE TRÁMITES",
      "Selecciona un trámite para consultar su comportamiento por año.",
      {
        actions: "",
        content: `
          <div class="volumetry-content">
            <section class="demand-section" aria-labelledby="demandTitle">
              <div class="demand-heading">
                <div>
                  <span class="demand-eyebrow">RANKING ACUMULADO</span>
                  <h2 id="demandTitle">Trámites con mayor demanda</h2>
                </div>
                <span class="demand-period">2021 — 2027</span>
              </div>
              <div class="demand-grid" data-role="demand-grid"></div>
            </section>
            <section class="tramite-detail" data-role="tramite-detail" aria-live="polite"></section>
          </div>`
      }
    );

    const grid = contentView.querySelector("[data-role='demand-grid']");
    DEMAND_RANKING.forEach(([rank, name]) => {
      const row = findVolumetryRow(name);
      const card = document.createElement("button");
      card.type = "button";
      card.className = `demand-card${rank === "1" ? " is-selected" : ""}`;
      card.dataset.tramite = row ? row[0] : name;

      const cardRank = document.createElement("span");
      cardRank.className = "demand-rank";
      cardRank.textContent = rank.padStart(2, "0");

      const cardContent = document.createElement("span");
      cardContent.className = "demand-card-content";
      const cardTitle = document.createElement("strong");
      cardTitle.textContent = name;
      const cardTotal = document.createElement("b");
      const totalValue = row
        ? row.slice(1).reduce((sum, value) => sum + Number(String(value).replaceAll(".", "")), 0)
        : 0;
      cardTotal.textContent = totalValue.toLocaleString("es-CO");
      const cardLabel = document.createElement("small");
      cardLabel.textContent = "Trámites acumulados";
      cardContent.append(cardTitle, cardTotal, cardLabel);
      card.append(cardRank, cardContent);
      grid.append(card);
    });

    showTramiteDetail(DEMAND_RANKING[0][1]);
  }

  function showTramiteDetail(name) {
    const row = findVolumetryRow(name);
    if (!row) return;

    const detail = contentView.querySelector("[data-role='tramite-detail']");
    const years = ["2021", "2022", "2023", "2024", "2025", "2026", "2027"];
    const values = row.slice(1).map((value) => Number(String(value).replaceAll(".", "")));
    const maxValue = Math.max(...values);

    detail.innerHTML = "";
    const heading = document.createElement("div");
    heading.className = "detail-heading";
    const headingCopy = document.createElement("div");
    const eyebrow = document.createElement("span");
    eyebrow.textContent = "TRÁMITE SELECCIONADO";
    const title = document.createElement("h2");
    title.textContent = row[0];
    headingCopy.append(eyebrow, title);
    const total = document.createElement("div");
    total.className = "detail-total";
    const totalValue = values.reduce((sum, value) => sum + value, 0);
    total.innerHTML = `<strong>${totalValue.toLocaleString("es-CO")}</strong><span>Total acumulado</span>`;
    heading.append(headingCopy, total);

    const chart = document.createElement("div");
    chart.className = "year-chart";
    years.forEach((year, index) => {
      const item = document.createElement("div");
      item.className = "year-bar";
      const value = document.createElement("strong");
      value.textContent = row[index + 1];
      const track = document.createElement("div");
      track.className = "year-bar-track";
      const fill = document.createElement("span");
      fill.style.height = `${Math.max(12, (values[index] / maxValue) * 100)}%`;
      if (year === "2027") {
        item.className = "year-bar year-bar-projection";
        fill.style.background = "linear-gradient(180deg, #d6aa32, #a97812)";
      }
      track.append(fill);
      const label = document.createElement("small");
      label.textContent = year;
      item.append(value, track, label);
      chart.append(item);
    });

    detail.append(heading, chart);
  }

  /* Eventos delegados para botones de inicio, regreso y zoom */
  document.addEventListener("click", (event) => {
    const demandCard = event.target.closest("[data-tramite]");
    if (demandCard) {
      document.querySelectorAll("[data-tramite]").forEach((card) => card.classList.remove("is-selected"));
      demandCard.classList.add("is-selected");
      showTramiteDetail(demandCard.dataset.tramite);
      return;
    }

    const navigationButton = event.target.closest("[data-view]");
    if (navigationButton) {
      const { view } = navigationButton.dataset;
      if (view === "budget") showBudget();
      else if (view === "budget-2026") showBudget(BUDGETS["budget-2026"]);
      else if (view === "income") showVolumetry();
      else if (VIEWS[view]) showImageView(VIEWS[view]);
      return;
    }

    const actionButton = event.target.closest("[data-action]");
    if (!actionButton) return;
    if (actionButton.dataset.action === "home") returnHome();
    if (actionButton.dataset.action === "zoom-in" || actionButton.dataset.action === "zoom-out") {
      activeImageZoom = Math.min(2.5, Math.max(.5, activeImageZoom + (actionButton.dataset.action === "zoom-in" ? .2 : -.2)));
      const image = contentView.querySelector(".zoomable-image");
      if (image) image.style.setProperty("--image-zoom", activeImageZoom);
      const zoomValue = contentView.querySelector("[data-role='zoom-value']");
      if (zoomValue) zoomValue.textContent = `${Math.round(activeImageZoom * 100)}%`;
    }
  });

  homeLink.addEventListener("click", (event) => {
    event.preventDefault();
    returnHome();
  });
})();
