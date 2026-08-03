/* =========================================================
   VISUALIZADOR PEAGA
   Panel ejecutivo + compromisos + articulación PEAGA-PMDOT
========================================================= */

/* =========================
   ESTADO GENERAL
========================= */

let datosPEAGA = [];
let datosPMDOT = [];

let datosFiltrados = [];
let datosVista = [];

let textoBusquedaTabla = "";

let vistaActual = "PANEL";
let compromisoSeleccionado = null;

let chartCompromisos = null;
let chartEstados = null;
let chartResponsables = null;
let chartTendencia = null;

const NOMBRE_HOJA_PMDOT = "Articulación PEAGA - PMDOT";

const ordenSemestres = [
  "S1 2024",
  "S2 2024",
  "S1 2025",
  "S2 2025",
  "S1 2026",
  "S2 2026",
  "S1 2027",
  "S2 2027"
];


/* =========================
   UTILIDADES DEL DOM
========================= */

function obtenerElemento(id) {
  return document.getElementById(id);
}

function mostrarElemento(id, tipoDisplay = "block") {
  const elemento = obtenerElemento(id);

  if (elemento) {
    elemento.style.display = tipoDisplay;
  }
}

function ocultarElemento(id) {
  const elemento = obtenerElemento(id);

  if (elemento) {
    elemento.style.display = "none";
  }
}

function obtenerPanelTablaDetalle() {
  const tabla = obtenerElemento("tablaHitos");

  if (!tabla) return null;

  return tabla.closest(".table-panel");
}

function mostrarPanelTablaDetalle() {
  const panel = obtenerPanelTablaDetalle();

  if (panel) {
    panel.style.display = "block";
  }
}

function ocultarPanelTablaDetalle() {
  const panel = obtenerPanelTablaDetalle();

  if (panel) {
    panel.style.display = "none";
  }
}

function escaparHTML(valor) {
  return String(valor ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}


/* =========================
   CARGA DEL EXCEL
========================= */

async function cargarExcel() {
  try {
    const respuesta = await fetch("data/Avances PEAGA.xlsx", {
      cache: "no-store"
    });

    if (!respuesta.ok) {
      throw new Error(
        `No se pudo cargar el Excel. Código HTTP: ${respuesta.status}`
      );
    }

    const arrayBuffer = await respuesta.arrayBuffer();

    const workbook = XLSX.read(arrayBuffer, {
      type: "array"
    });

    datosPEAGA = [];
    datosPMDOT = [];

    workbook.SheetNames.forEach(nombreHojaOriginal => {
      const nombreHoja = String(nombreHojaOriginal).trim();
      const hoja = workbook.Sheets[nombreHojaOriginal];

      const datos = XLSX.utils.sheet_to_json(hoja, {
        defval: ""
      });

      if (nombreHoja === NOMBRE_HOJA_PMDOT) {
        datosPMDOT = datos
          .map(normalizarFilaPMDOT)
          .filter(fila => fila.compromiso !== "");

        return;
      }

      datos.forEach(fila => {
        fila.Semestre = nombreHoja;
        datosPEAGA.push(fila);
      });
    });

    if (!datosPEAGA.length) {
      throw new Error(
        "No se encontraron registros PEAGA en las hojas semestrales."
      );
    }

    crearVistaPMDOT();
    cargarFiltroSemestre();
    activarBuscadorTabla();
    aplicarFiltro();

  } catch (error) {
    console.error("Error al cargar el visualizador:", error);

    mostrarErrorGeneral(
      "No fue posible cargar la información del PEAGA. " +
      "Verifica que Live Server esté activo y que el archivo " +
      "'data/Avances PEAGA.xlsx' exista."
    );
  }
}

function normalizarFilaPMDOT(fila) {
  const compromiso =
    fila["Compromiso"] ??
    fila["N° Compromiso"] ??
    fila["Número de Compromiso"] ??
    "";

  const eje =
    fila["Eje del PMDOT"] ??
    fila["Eje PMDOT"] ??
    "";

  const nombre =
    fila["Nombre del Compromiso"] ??
    fila["Compromiso PEAGA"] ??
    "";

  return {
    compromiso: String(compromiso).trim(),
    eje: String(eje).trim(),
    nombre: String(nombre).trim()
  };
}

function mostrarErrorGeneral(mensaje) {
  const main = document.querySelector(".main");

  if (!main) return;

  const alerta = document.createElement("div");
  alerta.className = "error-general";

  alerta.innerHTML = `
    <strong>Error de carga</strong>
    <p>${escaparHTML(mensaje)}</p>
  `;

  main.prepend(alerta);
}


/* =========================
   FILTRO DE SEMESTRE
========================= */

function cargarFiltroSemestre() {
  const filtro = obtenerElemento("filtroSemestre");

  if (!filtro) return;

  filtro.innerHTML = "";

  const semestres = [...new Set(
    datosPEAGA
      .map(fila => fila.Semestre)
      .filter(Boolean)
  )];

  semestres.forEach(semestre => {
    const option = document.createElement("option");

    option.value = semestre;
    option.textContent = semestre;

    filtro.appendChild(option);
  });

  filtro.addEventListener("change", () => {
    vistaActual = "PANEL";
    compromisoSeleccionado = null;
    textoBusquedaTabla = "";

    const buscador = obtenerElemento("buscadorTabla");

    if (buscador) {
      buscador.value = "";
    }

    aplicarFiltro();
  });
}

function aplicarFiltro() {
  const filtro = obtenerElemento("filtroSemestre");

  if (!filtro) return;

  const semestre = filtro.value;

  datosFiltrados = datosPEAGA.filter(
    fila => fila.Semestre === semestre
  );

  const periodoActual = obtenerElemento("periodoActual");

  if (periodoActual) {
    periodoActual.textContent = semestre;
  }

  cargarMenuNavegacion();
  aplicarVista();
}


/* =========================
   MENÚ DE NAVEGACIÓN
========================= */

function cargarMenuNavegacion() {
  const menu = obtenerElemento("menuCompromisos");

  if (!menu) return;

  menu.innerHTML = "";

  agregarBotonPanel(menu);
  agregarBotonPMDOT(menu);
  agregarSeparadorMenu(menu);
  agregarBotonesCompromisos(menu);
}

function agregarBotonPanel(menu) {
  const boton = document.createElement("button");

  boton.type = "button";
  boton.className =
    vistaActual === "PANEL"
      ? "commitment-btn active"
      : "commitment-btn";

  boton.dataset.vista = "PANEL";
  boton.textContent = "Panel ejecutivo";

  boton.addEventListener("click", () => {
    vistaActual = "PANEL";
    compromisoSeleccionado = null;
    textoBusquedaTabla = "";

    limpiarBuscador();
    aplicarVista();
  });

  menu.appendChild(boton);
}

function agregarBotonPMDOT(menu) {
  const boton = document.createElement("button");

  boton.type = "button";
  boton.className =
    vistaActual === "PMDOT"
      ? "commitment-btn active"
      : "commitment-btn";

  boton.dataset.vista = "PMDOT";
  boton.textContent = "Articulación PEAGA - PMDOT";

  boton.addEventListener("click", () => {
    vistaActual = "PMDOT";
    compromisoSeleccionado = null;
    textoBusquedaTabla = "";

    limpiarBuscador();
    aplicarVista();
  });

  menu.appendChild(boton);
}

function agregarSeparadorMenu(menu) {
  const separador = document.createElement("div");

  separador.className = "commitment-menu-label";
  separador.textContent = "Detalle por compromiso";

  menu.appendChild(separador);
}

function agregarBotonesCompromisos(menu) {
  const compromisos = [...new Set(
    datosFiltrados
      .map(fila => fila["N° Compromiso"])
      .filter(
        compromiso =>
          compromiso !== undefined &&
          compromiso !== null &&
          compromiso !== ""
      )
  )].sort((a, b) => Number(a) - Number(b));

  compromisos.forEach(compromiso => {
    const boton = document.createElement("button");

    boton.type = "button";

    const activo =
      vistaActual === "COMPROMISO" &&
      String(compromisoSeleccionado) === String(compromiso);

    boton.className = activo
      ? "commitment-btn active"
      : "commitment-btn";

    boton.dataset.vista = "COMPROMISO";
    boton.dataset.compromiso = String(compromiso);
    boton.textContent = `Compromiso ${compromiso}`;

    boton.addEventListener("click", () => {
      abrirCompromiso(compromiso);
    });

    menu.appendChild(boton);
  });
}

function abrirCompromiso(compromiso) {
  vistaActual = "COMPROMISO";
  compromisoSeleccionado = compromiso;
  textoBusquedaTabla = "";

  limpiarBuscador();
  aplicarVista();

  const main = document.querySelector(".main");

  if (main) {
    main.scrollTo({
      top: 0,
      behavior: "smooth"
    });
  }

  window.scrollTo({
    top: 0,
    behavior: "smooth"
  });
}

function limpiarBuscador() {
  const buscador = obtenerElemento("buscadorTabla");

  if (buscador) {
    buscador.value = "";
  }
}


/* =========================
   CONTROL DE VISTAS
========================= */

function aplicarVista() {
  actualizarBotonesNavegacion();

  switch (vistaActual) {
    case "PMDOT":
      mostrarVistaPMDOT();
      break;

    case "COMPROMISO":
      mostrarVistaCompromiso();
      break;

    case "PANEL":
    default:
      mostrarVistaPanel();
      break;
  }

  calcularKPIs();
}

function mostrarVistaPanel() {
  datosVista = [...datosFiltrados];

  mostrarElemento("resumenGeneral");
  ocultarElemento("detalleCompromiso");
  ocultarElemento("articulacionPMDOT");

  mostrarPanelTablaDetalle();

  crearGraficoCompromisos();
  crearGraficoEstados();
  crearGraficoResponsables();
  crearGraficoTendencia();

  actualizarResumenEstados();
  crearTablaResumenCompromisos();
  crearTabla();
}

function mostrarVistaCompromiso() {
  datosVista = datosFiltrados.filter(
    fila =>
      String(fila["N° Compromiso"]) ===
      String(compromisoSeleccionado)
  );

  ocultarElemento("resumenGeneral");
  mostrarElemento("detalleCompromiso");
  ocultarElemento("articulacionPMDOT");

  mostrarPanelTablaDetalle();

  actualizarDetalleCompromiso();
  crearTarjetasHitos();
  crearTabla();
}

function mostrarVistaPMDOT() {
  datosVista = [...datosFiltrados];

  ocultarElemento("resumenGeneral");
  ocultarElemento("detalleCompromiso");
  mostrarElemento("articulacionPMDOT");

  ocultarPanelTablaDetalle();

  renderizarVistaPMDOT();
}

function actualizarBotonesNavegacion() {
  const botones = document.querySelectorAll(".commitment-btn");

  botones.forEach(boton => {
    const vistaBoton = boton.dataset.vista;
    const compromisoBoton = boton.dataset.compromiso;

    let activo = false;

    if (vistaActual === "PANEL" && vistaBoton === "PANEL") {
      activo = true;
    }

    if (vistaActual === "PMDOT" && vistaBoton === "PMDOT") {
      activo = true;
    }

    if (
      vistaActual === "COMPROMISO" &&
      vistaBoton === "COMPROMISO" &&
      String(compromisoBoton) === String(compromisoSeleccionado)
    ) {
      activo = true;
    }

    boton.classList.toggle("active", activo);
  });
}


/* =========================
   VISTA PMDOT
========================= */

function crearVistaPMDOT() {
  if (obtenerElemento("articulacionPMDOT")) return;

  const main = document.querySelector(".main");

  if (!main) return;

  const seccion = document.createElement("section");

  seccion.id = "articulacionPMDOT";
  seccion.className = "pmdot-view";
  seccion.style.display = "none";

  seccion.innerHTML = `
    <div class="pmdot-header">
      <div>
        <span class="pmdot-eyebrow">
          Alineación estratégica
        </span>

        <h2>
          Articulación PEAGA - PMDOT
        </h2>

        <p>
          Relación entre los ejes del Plan Metropolitano de
          Desarrollo y Ordenamiento Territorial y los compromisos
          del Plan Estratégico de Acción de Gobierno Abierto.
        </p>
      </div>
    </div>

    <div class="pmdot-table-card">

      <div class="pmdot-table-wrapper">

        <table class="pmdot-table">

          <thead>
            <tr>
              <th>Eje del PMDOT</th>
              <th>Nombre del compromiso</th>
            </tr>
          </thead>

          <tbody id="contenedorPMDOT"></tbody>

        </table>

      </div>

      <div class="pmdot-table-help">
        Selecciona una fila para consultar el detalle del compromiso.
      </div>

    </div>

    <div class="pmdot-footer">
      <p>
        <strong>Fuente:</strong> MDMQ/PMDOT
      </p>

      <p>
        <strong>Elaboración:</strong> propia
      </p>
    </div>
  `;

  const tablaDetalle = obtenerPanelTablaDetalle();

  if (tablaDetalle) {
    main.insertBefore(seccion, tablaDetalle);
  } else {
    main.appendChild(seccion);
  }
}


function renderizarVistaPMDOT() {
  const contenedor = obtenerElemento("contenedorPMDOT");

  if (!contenedor) return;

  contenedor.innerHTML = "";

  if (!datosPMDOT.length) {
    const filaVacia = document.createElement("tr");

    filaVacia.innerHTML = `
      <td colspan="2">

        <div class="pmdot-empty">

          <strong>
            No existe información de articulación.
          </strong>

          <p>
            Verifica que el Excel contenga la pestaña
            “${escaparHTML(NOMBRE_HOJA_PMDOT)}”.
          </p>

        </div>

      </td>
    `;

    contenedor.appendChild(filaVacia);

    return;
  }

  const registrosOrdenados = [...datosPMDOT].sort(
    (a, b) => Number(a.compromiso) - Number(b.compromiso)
  );

  registrosOrdenados.forEach(registro => {
    const fila = document.createElement("tr");

    fila.className = "pmdot-row";
    fila.tabIndex = 0;
    fila.dataset.compromiso = registro.compromiso;

    fila.setAttribute(
      "aria-label",
      `Abrir detalle del compromiso ${registro.compromiso}`
    );

    const nombreCompromiso =
      registro.nombre ||
      obtenerNombreCompromiso(registro.compromiso) ||
      "Sin nombre registrado";

    fila.innerHTML = `
      <td class="pmdot-axis-cell">

        <span class="pmdot-axis-name">
          ${
            escaparHTML(
              registro.eje ||
              "Sin eje registrado"
            )
          }
        </span>

      </td>

      <td class="pmdot-commitment-cell">

        <div class="pmdot-commitment-content">

          <span class="pmdot-commitment-number">
            Compromiso ${
              escaparHTML(registro.compromiso)
            }
          </span>

          <span class="pmdot-commitment-name">
            ${escaparHTML(nombreCompromiso)}
          </span>

          <span class="pmdot-row-action">
            Ver compromiso →
          </span>

        </div>

      </td>
    `;

    fila.addEventListener("click", () => {
      abrirCompromiso(registro.compromiso);
    });

    fila.addEventListener("keydown", evento => {
      if (
        evento.key === "Enter" ||
        evento.key === " "
      ) {
        evento.preventDefault();

        abrirCompromiso(
          registro.compromiso
        );
      }
    });

    contenedor.appendChild(fila);
  });
}

function obtenerNombreCompromiso(numeroCompromiso) {
  const fila = datosFiltrados.find(
    registro =>
      String(registro["N° Compromiso"]) ===
      String(numeroCompromiso)
  );

  if (!fila) return "";

  return (
    fila["Compromiso"] ||
    fila["Nombre del Compromiso"] ||
    fila["Meta Compromiso"] ||
    ""
  );
}

function obtenerResumenCompromiso(numeroCompromiso) {
  return resumenPorCompromiso().find(
    item =>
      String(item.compromiso) ===
      String(numeroCompromiso)
  );
}


/* =========================
   CÁLCULOS GENERALES
========================= */

function limpiarPorcentaje(valor) {
  if (
    valor === undefined ||
    valor === null ||
    valor === ""
  ) {
    return 0;
  }

  if (typeof valor === "number") {
    return valor <= 1
      ? valor * 100
      : valor;
  }

  const numero = parseFloat(
    String(valor)
      .replace("%", "")
      .replace(",", ".")
  );

  return Number.isFinite(numero)
    ? numero
    : 0;
}

function calcularAvanceEsperado(semestre) {
  const texto = String(semestre);

  if (texto.includes("2024") && texto.includes("S1")) return 12.5;
  if (texto.includes("2024") && texto.includes("S2")) return 25;

  if (texto.includes("2025") && texto.includes("S1")) return 37.5;
  if (texto.includes("2025") && texto.includes("S2")) return 50;

  if (texto.includes("2026") && texto.includes("S1")) return 62.5;
  if (texto.includes("2026") && texto.includes("S2")) return 75;

  if (texto.includes("2027") && texto.includes("S1")) return 87.5;
  if (texto.includes("2027") && texto.includes("S2")) return 100;

  return 0;
}

function obtenerEstado(avance, esperado) {
  if (avance >= 100) return "Cumplido";
  if (avance === 0) return "Sin información";

  const brecha = avance - esperado;

  if (brecha > 10) return "Adelantado";
  if (brecha >= -10) return "En línea";
  if (brecha >= -25) return "Revisar";

  return "Crítico";
}

function claseEstado(estado) {
  if (estado === "Cumplido") return "done";
  if (estado === "Adelantado") return "ahead";
  if (estado === "En línea") return "ok";
  if (estado === "Revisar") return "review";
  if (estado === "Crítico") return "critical";

  return "empty";
}

function promedio(lista) {
  if (!lista.length) return 0;

  return lista.reduce(
    (acumulado, valor) => acumulado + valor,
    0
  ) / lista.length;
}


/* =========================
   KPI SUPERIORES
========================= */

function calcularKPIs() {
  const compromisos = new Set(
    datosFiltrados
      .map(fila => fila["N° Compromiso"])
      .filter(
        valor =>
          valor !== undefined &&
          valor !== null &&
          valor !== ""
      )
  );

  const hitos = datosFiltrados.length;

  const avances = datosFiltrados.map(
    fila => limpiarPorcentaje(fila["% Avance"])
  );

  const promedioGeneral = promedio(avances);

  const filtro = obtenerElemento("filtroSemestre");
  const semestre = filtro ? filtro.value : "";

  const esperado = calcularAvanceEsperado(semestre);
  const brecha = promedioGeneral - esperado;
  const estado = obtenerEstado(promedioGeneral, esperado);

  asignarTexto("compromisos", compromisos.size);
  asignarTexto("hitos", hitos);
  asignarTexto("avanceReal", `${promedioGeneral.toFixed(1)}%`);
  asignarTexto("avanceEsperado", `${esperado.toFixed(1)}%`);

  asignarTexto(
    "brecha",
    `${brecha > 0 ? "+" : ""}${brecha.toFixed(1)}%`
  );

  asignarTexto("estadoGeneral", estado);

  const resumenCompromisos = resumenPorCompromiso();

  const riesgo = resumenCompromisos.filter(
    item =>
      item.estado === "Revisar" ||
      item.estado === "Crítico"
  ).length;

  asignarTexto("compromisosRiesgo", riesgo);

  asignarTexto(
    "porcentajeRiesgo",
    compromisos.size > 0
      ? `${((riesgo / compromisos.size) * 100).toFixed(1)}% del total`
      : "0% del total"
  );

  actualizarDescripcionEstadoGeneral(estado);
}

function asignarTexto(id, valor) {
  const elemento = obtenerElemento(id);

  if (elemento) {
    elemento.textContent = valor;
  }
}

function actualizarDescripcionEstadoGeneral(estado) {
  const descripcion = obtenerElemento("estadoDescripcion");

  if (!descripcion) return;

  const textos = {
    "Cumplido": "Cumplimiento total del periodo",
    "Adelantado": "Avance por encima de lo esperado",
    "En línea": "Avance dentro del rango esperado",
    "Revisar": "El periodo requiere seguimiento",
    "Crítico": "Avance significativamente retrasado",
    "Sin información": "No existe información suficiente"
  };

  descripcion.textContent =
    textos[estado] ||
    "Rendimiento del periodo";
}


/* =========================
   AGRUPACIONES
========================= */

function promedioPorCampo(campo, baseDatos = datosVista) {
  const agrupado = {};

  baseDatos.forEach(fila => {
    const llave = fila[campo] || "Sin dato";
    const avance = limpiarPorcentaje(fila["% Avance"]);

    if (!agrupado[llave]) {
      agrupado[llave] = [];
    }

    agrupado[llave].push(avance);
  });

  return Object.keys(agrupado).map(llave => ({
    nombre: llave,
    valor: promedio(agrupado[llave])
  }));
}


/* =========================
   GRÁFICO DE COMPROMISOS
========================= */

function crearGraficoCompromisos() {
  const canvas = obtenerElemento("graficoCompromisos");

  if (!canvas) return;

  const datos = promedioPorCampo(
    "N° Compromiso",
    datosFiltrados
  );

  const filtro = obtenerElemento("filtroSemestre");
  const semestre = filtro ? filtro.value : "";

  const esperado = calcularAvanceEsperado(semestre);

  if (chartCompromisos) {
    chartCompromisos.destroy();
  }

  chartCompromisos = new Chart(canvas, {
    type: "bar",

    data: {
      labels: datos.map(
        item => `Compromiso ${item.nombre}`
      ),

      datasets: [
        {
          label: "Avance promedio",
          data: datos.map(item => item.valor),
          backgroundColor: "#2563eb",
          borderRadius: 8
        },
        {
          type: "line",
          label: "Proyección PEAGA",
          data: datos.map(() => esperado),
          borderColor: "#94a3b8",
          borderDash: [6, 6],
          pointRadius: 0,
          borderWidth: 2
        }
      ]
    },

    options: {
      responsive: true,
      maintainAspectRatio: false,

      layout: {
        padding: {
          top: 24,
          right: 25
        }
      },

      plugins: {
        legend: {
          position: "bottom"
        },

        tooltip: {
          callbacks: {
            label(context) {
              return `${context.dataset.label}: ${Number(
                context.raw
              ).toFixed(1)}%`;
            }
          }
        }
      },

      scales: {
        y: {
          beginAtZero: true,
          max: 100,

          ticks: {
            callback: valor => `${valor}%`
          }
        }
      }
    },

    plugins: [pluginEtiquetasBarras]
  });
}


/* =========================
   GRÁFICO DE ESTADOS
========================= */

function crearGraficoEstados() {
  const canvas = obtenerElemento("graficoEstados");

  if (!canvas) return;

  const conteo = contarEstados(datosFiltrados);

  if (chartEstados) {
    chartEstados.destroy();
  }

  chartEstados = new Chart(canvas, {
    type: "doughnut",

    data: {
      labels: Object.keys(conteo),

      datasets: [{
        data: Object.values(conteo),

        backgroundColor: [
          "#3b82f6",
          "#14b8a6",
          "#22c55e",
          "#f59e0b",
          "#ef4444",
          "#9ca3af"
        ]
      }]
    },

    options: {
      responsive: true,
      maintainAspectRatio: false,

      plugins: {
        legend: {
          position: "bottom"
        },

        tooltip: {
          callbacks: {
            label(context) {
              const total = context.dataset.data.reduce(
                (acumulado, valor) => acumulado + valor,
                0
              );

              const valor = context.raw;

              const porcentaje = total > 0
                ? ((valor / total) * 100).toFixed(1)
                : "0.0";

              return (
                `${context.label}: ` +
                `${valor} hitos (${porcentaje}%)`
              );
            }
          }
        }
      }
    }
  });
}


/* =========================
   GRÁFICO DE RESPONSABLES
========================= */

function crearGraficoResponsables() {
  const canvas = obtenerElemento("graficoResponsables");

  if (!canvas) return;

  const datos = promedioPorCampo(
    "Responsable",
    datosFiltrados
  ).sort(
    (a, b) => b.valor - a.valor
  );

  if (chartResponsables) {
    chartResponsables.destroy();
  }

  chartResponsables = new Chart(canvas, {
    type: "bar",

    data: {
      labels: datos.map(item => item.nombre),

      datasets: [{
        label: "Avance promedio",
        data: datos.map(item => item.valor),
        backgroundColor: "#0ea5e9",
        borderRadius: 8
      }]
    },

    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,

      layout: {
        padding: {
          right: 70
        }
      },

      plugins: {
        legend: {
          display: false
        },

        tooltip: {
          callbacks: {
            label(context) {
              return `${Number(context.raw).toFixed(1)}%`;
            }
          }
        }
      },

      scales: {
        x: {
          beginAtZero: true,
          max: 110,

          ticks: {
            callback: valor =>
              valor <= 100
                ? `${valor}%`
                : ""
          }
        }
      }
    },

    plugins: [pluginEtiquetasBarras]
  });
}


/* =========================
   GRÁFICO DE TENDENCIA
========================= */

function crearGraficoTendencia() {
  const canvas = obtenerElemento("graficoTendencia");

  if (!canvas) return;

  const esperado = ordenSemestres.map(
    semestre => calcularAvanceEsperado(semestre)
  );

  const real = ordenSemestres.map(semestreCorto => {
    const registros = datosPEAGA.filter(
      fila =>
        String(fila.Semestre).includes(semestreCorto)
    );

    if (!registros.length) return null;

    const avances = registros.map(
      fila => limpiarPorcentaje(fila["% Avance"])
    );

    return promedio(avances);
  });

  if (chartTendencia) {
    chartTendencia.destroy();
  }

  chartTendencia = new Chart(canvas, {
    type: "line",

    data: {
      labels: ordenSemestres,

      datasets: [
        {
          label: "Avance real promedio",
          data: real,
          borderColor: "#2563eb",
          backgroundColor: "rgba(37,99,235,0.12)",
          tension: 0.35,
          fill: true,
          pointRadius: 4
        },
        {
          label: "Proyección PEAGA",
          data: esperado,
          borderColor: "#94a3b8",
          borderDash: [6, 6],
          tension: 0.35,
          pointRadius: 3
        }
      ]
    },

    options: {
      responsive: true,
      maintainAspectRatio: false,

      layout: {
        padding: {
          top: 24,
          right: 20
        }
      },

      plugins: {
        legend: {
          position: "bottom"
        },

        tooltip: {
          callbacks: {
            label(context) {
              if (context.raw === null) {
                return `${context.dataset.label}: sin dato`;
              }

              return (
                `${context.dataset.label}: ` +
                `${Number(context.raw).toFixed(1)}%`
              );
            }
          }
        }
      },

      scales: {
        y: {
          beginAtZero: true,
          max: 100,

          ticks: {
            callback: valor => `${valor}%`
          }
        }
      }
    }
  });
}


/* =========================
   ESTADOS
========================= */

function contarEstados(baseDatos) {
  const filtro = obtenerElemento("filtroSemestre");
  const semestre = filtro ? filtro.value : "";

  const esperado = calcularAvanceEsperado(semestre);

  const conteo = {
    "Cumplido": 0,
    "Adelantado": 0,
    "En línea": 0,
    "Revisar": 0,
    "Crítico": 0,
    "Sin información": 0
  };

  baseDatos.forEach(fila => {
    const avance = limpiarPorcentaje(
      fila["% Avance"]
    );

    const estado = obtenerEstado(
      avance,
      esperado
    );

    conteo[estado]++;
  });

  return conteo;
}

function actualizarResumenEstados() {
  const conteo = contarEstados(datosFiltrados);
  const total = datosFiltrados.length || 1;

  actualizarCajaEstado(
    "resCumplido",
    "resCumplidoPct",
    conteo["Cumplido"],
    total
  );

  actualizarCajaEstado(
    "resAdelantado",
    "resAdelantadoPct",
    conteo["Adelantado"],
    total
  );

  actualizarCajaEstado(
    "resLinea",
    "resLineaPct",
    conteo["En línea"],
    total
  );

  actualizarCajaEstado(
    "resRevisar",
    "resRevisarPct",
    conteo["Revisar"],
    total
  );

  actualizarCajaEstado(
    "resCritico",
    "resCriticoPct",
    conteo["Crítico"],
    total
  );

  actualizarCajaEstado(
    "resSinInfo",
    "resSinInfoPct",
    conteo["Sin información"],
    total
  );
}

function actualizarCajaEstado(
  idValor,
  idPorcentaje,
  valor,
  total
) {
  asignarTexto(idValor, valor);

  asignarTexto(
    idPorcentaje,
    `${((valor / total) * 100).toFixed(1)}%`
  );
}


/* =========================
   RESUMEN POR COMPROMISO
========================= */

function resumenPorCompromiso() {
  const filtro = obtenerElemento("filtroSemestre");
  const semestre = filtro ? filtro.value : "";

  const esperado = calcularAvanceEsperado(semestre);

  const compromisos = [...new Set(
    datosFiltrados
      .map(fila => fila["N° Compromiso"])
      .filter(
        valor =>
          valor !== undefined &&
          valor !== null &&
          valor !== ""
      )
  )].sort(
    (a, b) => Number(a) - Number(b)
  );

  return compromisos.map(compromiso => {
    const filas = datosFiltrados.filter(
      fila =>
        String(fila["N° Compromiso"]) ===
        String(compromiso)
    );

    const avances = filas.map(
      fila => limpiarPorcentaje(fila["% Avance"])
    );

    const avance = promedio(avances);
    const estado = obtenerEstado(avance, esperado);
    const brecha = avance - esperado;
    const conteo = contarEstados(filas);

    return {
      compromiso,
      avance,
      estado,
      brecha,
      hitos: filas.length,
      conteo
    };
  });
}

function crearTablaResumenCompromisos() {
  const tbody = obtenerElemento(
    "tablaResumenCompromisos"
  );

  if (!tbody) return;

  tbody.innerHTML = "";

  resumenPorCompromiso().forEach(item => {
    const clase = claseEstado(item.estado);

    const brechaTexto =
      `${item.brecha > 0 ? "+" : ""}` +
      `${item.brecha.toFixed(1)} pp`;

    const tr = document.createElement("tr");

    tr.className = "summary-commitment-row";
    tr.tabIndex = 0;

    tr.innerHTML = `
      <td>
        <strong>
          Compromiso ${escaparHTML(item.compromiso)}
        </strong>
      </td>

      <td>
        <div class="progress-cell">
          <div class="progress-bar">
            <div
              class="progress-fill"
              style="width:${Math.min(item.avance, 100)}%"
            ></div>
          </div>

          <strong>
            ${item.avance.toFixed(1)}%
          </strong>
        </div>
      </td>

      <td>
        <span class="badge ${clase}">
          ${escaparHTML(item.estado)}
        </span>
      </td>

      <td>
        <strong>${brechaTexto}</strong>
      </td>

      <td>${item.hitos}</td>
      <td>${item.conteo["Cumplido"]}</td>
      <td>${item.conteo["Adelantado"]}</td>
      <td>${item.conteo["En línea"]}</td>
      <td>${item.conteo["Revisar"]}</td>
      <td>${item.conteo["Crítico"]}</td>
      <td>${item.conteo["Sin información"]}</td>
    `;

    tr.addEventListener("click", () => {
      abrirCompromiso(item.compromiso);
    });

    tr.addEventListener("keydown", evento => {
      if (evento.key === "Enter") {
        abrirCompromiso(item.compromiso);
      }
    });

    tbody.appendChild(tr);
  });
}


/* =========================
   DETALLE DEL COMPROMISO
========================= */

function actualizarDetalleCompromiso() {
  if (
    vistaActual !== "COMPROMISO" ||
    compromisoSeleccionado === null
  ) {
    return;
  }

  const filtro = obtenerElemento("filtroSemestre");
  const semestre = filtro ? filtro.value : "";

  const esperado = calcularAvanceEsperado(semestre);

  const avances = datosVista.map(
    fila => limpiarPorcentaje(fila["% Avance"])
  );

  const avance = promedio(avances);
  const estado = obtenerEstado(avance, esperado);

  const responsables = new Set(
    datosVista
      .map(fila => fila["Responsable"])
      .filter(Boolean)
  );

  asignarTexto("detalleHitos", datosVista.length);
  asignarTexto("detalleResponsables", responsables.size);
  asignarTexto("detalleAvance", `${avance.toFixed(1)}%`);
  asignarTexto("detalleEstado", estado);

  const primeraFila = datosVista[0] || {};

  asignarTexto(
    "detalleTitulo",
    `Compromiso ${compromisoSeleccionado}`
  );

  asignarTexto(
    "detalleMeta",
    primeraFila["Compromiso"] ||
    primeraFila["Nombre del Compromiso"] ||
    primeraFila["Meta Compromiso"] ||
    obtenerNombreCompromiso(compromisoSeleccionado) ||
    "Sin descripción del compromiso."
  );
}


/* =========================
   TARJETAS DE HITOS
========================= */

function crearTarjetasHitos() {
  const contenedor = obtenerElemento("tarjetasHitos");

  if (!contenedor) return;

  contenedor.innerHTML = "";

  if (vistaActual !== "COMPROMISO") return;

  const filtro = obtenerElemento("filtroSemestre");
  const semestre = filtro ? filtro.value : "";

  const esperado = calcularAvanceEsperado(semestre);

  datosVista.forEach(fila => {
    contenedor.appendChild(
      crearTarjetaHito(fila, esperado)
    );
  });
}

function crearTarjetaHito(fila, esperado) {
  const avance = limpiarPorcentaje(
    fila["% Avance"]
  );

  const estado = obtenerEstado(
    avance,
    esperado
  );

  const clase = claseEstado(estado);

  const tarjeta = document.createElement("article");

  tarjeta.className = "milestone-card";

  tarjeta.innerHTML = `
    <h4>
      ${escaparHTML(fila["Hito"] || "Hito sin nombre")}
    </h4>

    <p>
      <strong>Meta:</strong>
      ${
        escaparHTML(
          fila["Meta Hito"] ||
          "Sin meta registrada"
        )
      }
    </p>

    <p>
      <strong>Responsable:</strong>
      ${
        escaparHTML(
          fila["Responsable"] ||
          "Sin responsable"
        )
      }
    </p>

    <p>
      <strong>Último avance:</strong>
      ${
        escaparHTML(
          fila["Avance Reportado"] ||
          "Sin avance reportado"
        )
      }
    </p>

    <div class="milestone-footer">
      <div class="progress-cell">
        <div class="progress-bar">
          <div
            class="progress-fill"
            style="width:${Math.min(avance, 100)}%"
          ></div>
        </div>

        <strong>
          ${avance.toFixed(1)}%
        </strong>
      </div>

      <span class="badge ${clase}">
        ${escaparHTML(estado)}
      </span>
    </div>
  `;

  return tarjeta;
}


/* =========================
   TABLA DE HITOS
========================= */

function crearTabla() {
  const tbody = obtenerElemento("tablaHitos");

  if (!tbody) return;

  tbody.innerHTML = "";

  const filtro = obtenerElemento("filtroSemestre");
  const semestre = filtro ? filtro.value : "";

  const esperado = calcularAvanceEsperado(semestre);

  const datosBase =
    vistaActual === "COMPROMISO"
      ? datosVista
      : datosFiltrados;

  const datosTabla = datosBase.filter(fila => {
    const avance = limpiarPorcentaje(
      fila["% Avance"]
    );

    const estado = obtenerEstado(
      avance,
      esperado
    );

    const textoFila = [
      fila["N° Compromiso"],
      fila["Compromiso"],
      fila["Hito"],
      fila["Meta Hito"],
      fila["Responsable"],
      fila["Avance Reportado"],
      fila["Observación"],
      estado,
      `${avance.toFixed(1)}%`
    ]
      .join(" ")
      .toLowerCase();

    return textoFila.includes(textoBusquedaTabla);
  });

  datosTabla.forEach(fila => {
    const avance = limpiarPorcentaje(
      fila["% Avance"]
    );

    const estado = obtenerEstado(
      avance,
      esperado
    );

    const clase = claseEstado(estado);

    const tr = document.createElement("tr");

    tr.innerHTML = `
      <td>
        Compromiso ${
          escaparHTML(fila["N° Compromiso"] || "")
        }
      </td>

      <td>
        ${escaparHTML(fila["Hito"] || "")}
      </td>

      <td>
        ${escaparHTML(fila["Responsable"] || "")}
      </td>

      <td>
        <div class="progress-cell">
          <div class="progress-bar">
            <div
              class="progress-fill"
              style="width:${Math.min(avance, 100)}%"
            ></div>
          </div>

          <strong>
            ${avance.toFixed(1)}%
          </strong>
        </div>
      </td>

      <td>
        <span class="badge ${clase}">
          ${escaparHTML(estado)}
        </span>
      </td>
    `;

    tbody.appendChild(tr);
  });
}


/* =========================
   BUSCADOR
========================= */

function activarBuscadorTabla() {
  const buscador = obtenerElemento("buscadorTabla");

  if (!buscador) return;

  buscador.addEventListener("input", () => {
    textoBusquedaTabla = buscador.value
      .toLowerCase()
      .trim();

    crearTabla();
  });
}


/* =========================
   ETIQUETAS DE GRÁFICOS
========================= */

const pluginEtiquetasBarras = {
  id: "pluginEtiquetasBarras",

  afterDatasetsDraw(chart) {
    const { ctx } = chart;

    chart.data.datasets.forEach(
      (dataset, datasetIndex) => {
        if (dataset.type === "line") return;

        const meta = chart.getDatasetMeta(
          datasetIndex
        );

        meta.data.forEach((barra, index) => {
          const valor = Number(dataset.data[index]);

          if (!Number.isFinite(valor)) return;

          ctx.save();

          ctx.font = "bold 12px Segoe UI";
          ctx.fillStyle = "#111827";
          ctx.textBaseline = "middle";

          if (chart.options.indexAxis === "y") {
            ctx.textAlign = "left";

            ctx.fillText(
              `${valor.toFixed(1)}%`,
              barra.x + 8,
              barra.y
            );
          } else {
            ctx.textAlign = "center";
            ctx.textBaseline = "bottom";

            ctx.fillText(
              `${valor.toFixed(1)}%`,
              barra.x,
              barra.y - 6
            );
          }

          ctx.restore();
        });
      }
    );
  }
};


/* =========================
   INICIO
========================= */

cargarExcel();