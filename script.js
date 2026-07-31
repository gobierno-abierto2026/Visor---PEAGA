let datosPEAGA = [];
let datosFiltrados = [];
let datosVista = [];

let textoBusquedaTabla = "";
let compromisoSeleccionado = "TODOS";

let chartCompromisos = null;
let chartEstados = null;
let chartResponsables = null;
let chartTendencia = null;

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

async function cargarExcel() {
  const respuesta = await fetch("data/Avances PEAGA.xlsx");
  const arrayBuffer = await respuesta.arrayBuffer();

  const workbook = XLSX.read(arrayBuffer, { type: "array" });

  workbook.SheetNames.forEach(nombreHoja => {
    const hoja = workbook.Sheets[nombreHoja];
    const datos = XLSX.utils.sheet_to_json(hoja);

    datos.forEach(fila => {
      fila.Semestre = nombreHoja;
      datosPEAGA.push(fila);
    });
  });

  cargarFiltroSemestre();
  activarBuscadorTabla();
  aplicarFiltro();
}

function cargarFiltroSemestre() {
  const filtro = document.getElementById("filtroSemestre");
  filtro.innerHTML = "";

  const semestres = [...new Set(datosPEAGA.map(fila => fila.Semestre))];

  semestres.forEach(semestre => {
    const option = document.createElement("option");
    option.value = semestre;
    option.textContent = semestre;
    filtro.appendChild(option);
  });

  filtro.addEventListener("change", function () {
    compromisoSeleccionado = "TODOS";
    textoBusquedaTabla = "";

    const buscador = document.getElementById("buscadorTabla");
    if (buscador) buscador.value = "";

    aplicarFiltro();
  });
}

function aplicarFiltro() {
  const semestre = document.getElementById("filtroSemestre").value;

  datosFiltrados = datosPEAGA.filter(fila => fila.Semestre === semestre);

  document.getElementById("periodoActual").textContent = semestre;

  cargarMenuCompromisos();
  aplicarVista();
}

function cargarMenuCompromisos() {
  const menu = document.getElementById("menuCompromisos");
  menu.innerHTML = "";

  const botonTodos = document.createElement("button");
  botonTodos.className = compromisoSeleccionado === "TODOS" ? "commitment-btn active" : "commitment-btn";
  botonTodos.textContent = "Todos los compromisos";
  botonTodos.onclick = function () {
    compromisoSeleccionado = "TODOS";
    aplicarVista();
  };

  menu.appendChild(botonTodos);

  const compromisos = [...new Set(datosFiltrados.map(fila => fila["N° Compromiso"]))]
    .filter(c => c !== undefined && c !== null && c !== "")
    .sort((a, b) => Number(a) - Number(b));

  compromisos.forEach(compromiso => {
    const boton = document.createElement("button");
    boton.className = String(compromisoSeleccionado) === String(compromiso) ? "commitment-btn active" : "commitment-btn";
    boton.textContent = "Compromiso " + compromiso;

    boton.onclick = function () {
      compromisoSeleccionado = compromiso;
      aplicarVista();
    };

    menu.appendChild(boton);
  });
}

function aplicarVista() {
  if (compromisoSeleccionado === "TODOS") {
    datosVista = [...datosFiltrados];

    document.getElementById("detalleCompromiso").style.display = "none";
    document.getElementById("resumenGeneral").style.display = "block";
  } else {
    datosVista = datosFiltrados.filter(fila => String(fila["N° Compromiso"]) === String(compromisoSeleccionado));

    document.getElementById("detalleCompromiso").style.display = "block";
    document.getElementById("resumenGeneral").style.display = "none";
  }

  actualizarBotonesCompromiso();

  calcularKPIs();
  actualizarDetalleCompromiso();
  crearGraficoCompromisos();
  crearGraficoEstados();
  crearGraficoResponsables();
  crearGraficoTendencia();
  actualizarResumenEstados();
  crearTablaResumenCompromisos();
  crearTarjetasHitos();
  crearTabla();
}

function actualizarBotonesCompromiso() {
  const botones = document.querySelectorAll(".commitment-btn");

  botones.forEach(boton => {
    const texto = boton.textContent.trim();

    if (compromisoSeleccionado === "TODOS" && texto === "Todos los compromisos") {
      boton.classList.add("active");
    } else if (texto === "Compromiso " + compromisoSeleccionado) {
      boton.classList.add("active");
    } else {
      boton.classList.remove("active");
    }
  });
}

function limpiarPorcentaje(valor) {
  if (valor === undefined || valor === null || valor === "") return 0;

  if (typeof valor === "number") {
    return valor <= 1 ? valor * 100 : valor;
  }

  return parseFloat(valor.toString().replace("%", "").replace(",", ".")) || 0;
}

function calcularAvanceEsperado(semestre) {
  if (semestre.includes("2024") && semestre.includes("S1")) return 12.5;
  if (semestre.includes("2024") && semestre.includes("S2")) return 25;
  if (semestre.includes("2025") && semestre.includes("S1")) return 37.5;
  if (semestre.includes("2025") && semestre.includes("S2")) return 50;
  if (semestre.includes("2026") && semestre.includes("S1")) return 62.5;
  if (semestre.includes("2026") && semestre.includes("S2")) return 75;
  if (semestre.includes("2027") && semestre.includes("S1")) return 87.5;
  if (semestre.includes("2027") && semestre.includes("S2")) return 100;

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
  return lista.reduce((a, b) => a + b, 0) / lista.length;
}

function calcularKPIs() {
  const compromisos = new Set(datosFiltrados.map(fila => fila["N° Compromiso"]));
  const hitos = datosFiltrados.length;

  const avances = datosFiltrados.map(fila => limpiarPorcentaje(fila["% Avance"]));
  const promedioGeneral = promedio(avances);

  const semestre = document.getElementById("filtroSemestre").value;
  const esperado = calcularAvanceEsperado(semestre);
  const brecha = promedioGeneral - esperado;
  const estado = obtenerEstado(promedioGeneral, esperado);

  document.getElementById("compromisos").textContent = compromisos.size;
  document.getElementById("hitos").textContent = hitos;
  document.getElementById("avanceReal").textContent = promedioGeneral.toFixed(1) + "%";
  document.getElementById("avanceEsperado").textContent = esperado.toFixed(1) + "%";
  document.getElementById("brecha").textContent = brecha > 0 ? "+" + brecha.toFixed(1) + "%" : brecha.toFixed(1) + "%";
  document.getElementById("estadoGeneral").textContent = estado;

  const resumenCompromisos = resumenPorCompromiso();
  const riesgo = resumenCompromisos.filter(c => c.estado === "Revisar" || c.estado === "Crítico").length;

  document.getElementById("compromisosRiesgo").textContent = riesgo;
  document.getElementById("porcentajeRiesgo").textContent =
    compromisos.size > 0 ? ((riesgo / compromisos.size) * 100).toFixed(1) + "% del total" : "0% del total";
}

function promedioPorCampo(campo, baseDatos = datosVista) {
  const agrupado = {};

  baseDatos.forEach(fila => {
    const llave = fila[campo] || "Sin dato";
    const avance = limpiarPorcentaje(fila["% Avance"]);

    if (!agrupado[llave]) agrupado[llave] = [];
    agrupado[llave].push(avance);
  });

  return Object.keys(agrupado).map(llave => {
    const valores = agrupado[llave];

    return {
      nombre: llave,
      valor: promedio(valores)
    };
  });
}

function crearGraficoCompromisos() {
  const datos = promedioPorCampo("N° Compromiso", datosVista);
  const semestre = document.getElementById("filtroSemestre").value;
  const esperado = calcularAvanceEsperado(semestre);

  if (chartCompromisos) chartCompromisos.destroy();

  chartCompromisos = new Chart(document.getElementById("graficoCompromisos"), {
    type: "bar",
    data: {
      labels: datos.map(d => "Compromiso " + d.nombre),
      datasets: [
        {
          label: "Avance promedio",
          data: datos.map(d => d.valor),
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
          right: 20
        }
      },
      plugins: {
        legend: {
          position: "bottom"
        },
        tooltip: {
          callbacks: {
            label: function(context) {
              return context.raw.toFixed(1) + "%";
            }
          }
        }
      },
      scales: {
        y: {
          beginAtZero: true,
          max: 100,
          ticks: {
            callback: value => value + "%"
          }
        }
      }
    },
    plugins: [pluginEtiquetasBarras]
  });
}

function crearGraficoEstados() {
  const conteo = contarEstados(datosVista);

  if (chartEstados) chartEstados.destroy();

  chartEstados = new Chart(document.getElementById("graficoEstados"), {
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
        legend: { position: "bottom" },
        tooltip: {
          callbacks: {
            label: function(context) {
              const total = context.dataset.data.reduce((a, b) => a + b, 0);
              const valor = context.raw;
              const porcentaje = total > 0 ? ((valor / total) * 100).toFixed(1) : 0;
              return `${context.label}: ${valor} hitos (${porcentaje}%)`;
            }
          }
        }
      }
    }
  });
}

function crearGraficoResponsables() {
  const datos = promedioPorCampo("Responsable", datosVista)
    .sort((a, b) => b.valor - a.valor);

  if (chartResponsables) chartResponsables.destroy();

  chartResponsables = new Chart(document.getElementById("graficoResponsables"), {
    type: "bar",
    data: {
      labels: datos.map(d => d.nombre),
      datasets: [{
        label: "Avance promedio",
        data: datos.map(d => d.valor),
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
          right: 55
        }
      },
      plugins: {
        legend: { display: false },
        tooltip: {
          callbacks: {
            label: function(context) {
              return context.raw.toFixed(1) + "%";
            }
          }
        }
      },
      scales: {
        x: {
          beginAtZero: true,
          max: 105,
          ticks: {
            callback: value => value <= 100 ? value + "%" : ""
          }
        }
      }
    },
    plugins: [pluginEtiquetasBarras]
  });
}

function crearGraficoTendencia() {
  const canvas = document.getElementById("graficoTendencia");
  if (!canvas) return;

  const labels = ordenSemestres;
  const esperado = labels.map(s => calcularAvanceEsperado(s));

  const real = labels.map(semestreCorto => {
    const hoja = datosPEAGA.filter(fila => fila.Semestre.includes(semestreCorto));
    if (!hoja.length) return null;

    const avances = hoja.map(fila => limpiarPorcentaje(fila["% Avance"]));
    return promedio(avances);
  });

  if (chartTendencia) chartTendencia.destroy();

  chartTendencia = new Chart(canvas, {
    type: "line",
    data: {
      labels: labels,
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
            label: function(context) {
              if (context.raw === null) return context.dataset.label + ": sin dato";
              return context.dataset.label + ": " + context.raw.toFixed(1) + "%";
            }
          }
        }
      },
      scales: {
        y: {
          beginAtZero: true,
          max: 100,
          ticks: {
            callback: value => value + "%"
          }
        }
      }
    }
  });
}

function contarEstados(baseDatos) {
  const semestre = document.getElementById("filtroSemestre").value;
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
    const avance = limpiarPorcentaje(fila["% Avance"]);
    const estado = obtenerEstado(avance, esperado);
    conteo[estado]++;
  });

  return conteo;
}

function actualizarResumenEstados() {
  const conteo = contarEstados(datosVista);
  const total = datosVista.length || 1;

  actualizarCajaEstado("resCumplido", "resCumplidoPct", conteo["Cumplido"], total);
  actualizarCajaEstado("resAdelantado", "resAdelantadoPct", conteo["Adelantado"], total);
  actualizarCajaEstado("resLinea", "resLineaPct", conteo["En línea"], total);
  actualizarCajaEstado("resRevisar", "resRevisarPct", conteo["Revisar"], total);
  actualizarCajaEstado("resCritico", "resCriticoPct", conteo["Crítico"], total);
  actualizarCajaEstado("resSinInfo", "resSinInfoPct", conteo["Sin información"], total);
}

function actualizarCajaEstado(idValor, idPct, valor, total) {
  const elValor = document.getElementById(idValor);
  const elPct = document.getElementById(idPct);

  if (elValor) elValor.textContent = valor;
  if (elPct) elPct.textContent = ((valor / total) * 100).toFixed(1) + "%";
}

function resumenPorCompromiso() {
  const semestre = document.getElementById("filtroSemestre").value;
  const esperado = calcularAvanceEsperado(semestre);

  const compromisos = [...new Set(datosFiltrados.map(fila => fila["N° Compromiso"]))]
    .filter(Boolean)
    .sort((a, b) => Number(a) - Number(b));

  return compromisos.map(compromiso => {
    const filas = datosFiltrados.filter(fila => String(fila["N° Compromiso"]) === String(compromiso));
    const avances = filas.map(fila => limpiarPorcentaje(fila["% Avance"]));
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
  const tbody = document.getElementById("tablaResumenCompromisos");
  if (!tbody) return;

  tbody.innerHTML = "";

  resumenPorCompromiso().forEach(item => {
    const clase = claseEstado(item.estado);
    const brechaTexto = item.brecha > 0 ? "+" + item.brecha.toFixed(1) + " pp" : item.brecha.toFixed(1) + " pp";

    const tr = document.createElement("tr");

    tr.innerHTML = `
      <td><strong>Compromiso ${item.compromiso}</strong></td>
      <td>
        <div class="progress-cell">
          <div class="progress-bar">
            <div class="progress-fill" style="width:${Math.min(item.avance, 100)}%"></div>
          </div>
          <strong>${item.avance.toFixed(1)}%</strong>
        </div>
      </td>
      <td><span class="badge ${clase}">${item.estado}</span></td>
      <td><strong>${brechaTexto}</strong></td>
      <td>${item.hitos}</td>
      <td>${item.conteo["Cumplido"]}</td>
      <td>${item.conteo["Adelantado"]}</td>
      <td>${item.conteo["En línea"]}</td>
      <td>${item.conteo["Revisar"]}</td>
      <td>${item.conteo["Crítico"]}</td>
      <td>${item.conteo["Sin información"]}</td>
    `;

    tbody.appendChild(tr);
  });
}

function actualizarDetalleCompromiso() {
  if (compromisoSeleccionado === "TODOS") return;

  const semestre = document.getElementById("filtroSemestre").value;
  const esperado = calcularAvanceEsperado(semestre);

  const avances = datosVista.map(fila => limpiarPorcentaje(fila["% Avance"]));
  const avance = promedio(avances);
  const estado = obtenerEstado(avance, esperado);

  const responsables = new Set(datosVista.map(fila => fila["Responsable"]).filter(Boolean));

  document.getElementById("detalleHitos").textContent = datosVista.length;
  document.getElementById("detalleResponsables").textContent = responsables.size;
  document.getElementById("detalleAvance").textContent = avance.toFixed(1) + "%";
  document.getElementById("detalleEstado").textContent = estado;

  const primeraFila = datosVista[0] || {};

  document.getElementById("detalleTitulo").textContent = "Compromiso " + compromisoSeleccionado;
  document.getElementById("detalleMeta").textContent =
    primeraFila["Compromiso"] ||
    primeraFila["Meta Compromiso"] ||
    "Sin descripción del compromiso.";
}

function crearTarjetasHitos() {
  const contenedor = document.getElementById("tarjetasHitos");
  if (!contenedor) return;

  contenedor.innerHTML = "";

  if (compromisoSeleccionado === "TODOS") return;

  const semestre = document.getElementById("filtroSemestre").value;
  const esperado = calcularAvanceEsperado(semestre);

  datosVista.forEach(fila => {
    contenedor.appendChild(crearTarjetaHito(fila, esperado));
  });
}

function crearTarjetaHito(fila, esperado) {
  const avance = limpiarPorcentaje(fila["% Avance"]);
  const estado = obtenerEstado(avance, esperado);
  const clase = claseEstado(estado);

  const tarjeta = document.createElement("div");
  tarjeta.className = "milestone-card";

  tarjeta.innerHTML = `
    <h4>${fila["Hito"] || "Hito sin nombre"}</h4>
    <p><strong>Meta:</strong> ${fila["Meta Hito"] || "Sin meta registrada"}</p>
    <p><strong>Responsable:</strong> ${fila["Responsable"] || "Sin responsable"}</p>
    <p><strong>Último avance:</strong> ${fila["Avance Reportado"] || "Sin avance reportado"}</p>

    <div class="milestone-footer">
      <div class="progress-cell">
        <div class="progress-bar">
          <div class="progress-fill" style="width:${Math.min(avance, 100)}%"></div>
        </div>
        <strong>${avance.toFixed(1)}%</strong>
      </div>

      <span class="badge ${clase}">${estado}</span>
    </div>
  `;

  return tarjeta;
}

function crearTabla() {
  const tbody = document.getElementById("tablaHitos");
  tbody.innerHTML = "";

  const semestre = document.getElementById("filtroSemestre").value;
  const esperado = calcularAvanceEsperado(semestre);

  const datosTabla = datosVista.filter(fila => {
    const avance = limpiarPorcentaje(fila["% Avance"]);
    const estado = obtenerEstado(avance, esperado);

    const textoFila = [
      fila["N° Compromiso"],
      fila["Hito"],
      fila["Responsable"],
      fila["Avance Reportado"],
      fila["Observación"],
      estado,
      avance.toFixed(1) + "%"
    ].join(" ").toLowerCase();

    return textoFila.includes(textoBusquedaTabla);
  });

  datosTabla.forEach(fila => {
    const avance = limpiarPorcentaje(fila["% Avance"]);
    const estado = obtenerEstado(avance, esperado);
    const clase = claseEstado(estado);

    const tr = document.createElement("tr");

    tr.innerHTML = `
      <td>Compromiso ${fila["N° Compromiso"] || ""}</td>
      <td>${fila["Hito"] || ""}</td>
      <td>${fila["Responsable"] || ""}</td>
      <td>
        <div class="progress-cell">
          <div class="progress-bar">
            <div class="progress-fill" style="width:${Math.min(avance, 100)}%"></div>
          </div>
          <strong>${avance.toFixed(1)}%</strong>
        </div>
      </td>
      <td><span class="badge ${clase}">${estado}</span></td>
    `;

    tbody.appendChild(tr);
  });
}

function activarBuscadorTabla() {
  const buscador = document.getElementById("buscadorTabla");

  if (!buscador) return;

  buscador.addEventListener("input", function () {
    textoBusquedaTabla = buscador.value.toLowerCase().trim();
    crearTabla();
  });
}

const pluginEtiquetasBarras = {
  id: "pluginEtiquetasBarras",

  afterDatasetsDraw(chart) {
    const { ctx } = chart;

    chart.data.datasets.forEach((dataset, datasetIndex) => {
      if (dataset.type === "line") return;

      const meta = chart.getDatasetMeta(datasetIndex);

      meta.data.forEach((bar, index) => {
        const valor = dataset.data[index];

        ctx.save();
        ctx.font = "bold 12px Segoe UI";
        ctx.fillStyle = "#111827";
        ctx.textAlign = "center";
        ctx.textBaseline = "bottom";

        if (chart.options.indexAxis === "y") {
          ctx.textAlign = "left";
          ctx.fillText(valor.toFixed(1) + "%", bar.x + 8, bar.y + 5);
        } else {
          ctx.fillText(valor.toFixed(1) + "%", bar.x, bar.y - 6);
        }

        ctx.restore();
      });
    });
  }
};

cargarExcel();