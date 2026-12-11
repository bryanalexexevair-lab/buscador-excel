"use strict";

const estado = document.querySelector("#estado");
const activar = document.querySelector("#activar");
const abrir = document.querySelector("#abrir");
const memoria = new Map();
let ultimo;
let dialogo;
let abriendo = false;
let actualizando;
let aviso = "";
let resultados = [];
let consulta = "";
let posicion = -1;

function enviar(datos) {
  dialogo?.messageChild(JSON.stringify(datos));
}

function informar() {
  enviar({ tipo: "estado", hoja: ultimo?.nombre, aviso, listo: Boolean(ultimo) });
}

async function leerHoja() {
  return Excel.run(async context => {
    const hoja = context.workbook.worksheets.getActiveWorksheet();
    hoja.load("id,name");
    await context.sync();

    if (!Motor.mensual(hoja.name) && !memoria.has(hoja.id)) {
      ultimo = undefined;
      return "Selecciona una pestaña con un nombre como DICIEMBRE 2026.";
    }

    ultimo = memoria.get(hoja.id);
    if (ultimo) ultimo.nombre = hoja.name;
    informar();
    const rango = hoja.getUsedRangeOrNullObject(true);
    rango.load("rowIndex,columnIndex,rowCount,columnCount");
    await context.sync();
    const indice = [];
    if (!rango.isNullObject) {
      const filasPorLote = Math.max(1, Math.min(500, Math.floor(15000 / rango.columnCount)));
      for (let offset = 0; offset < rango.rowCount; offset += filasPorLote) {
        const filas = Math.min(filasPorLote, rango.rowCount - offset);
        const bloque = hoja.getRangeByIndexes(rango.rowIndex + offset, rango.columnIndex, filas, rango.columnCount);
        bloque.load("text");
        await context.sync();
        Motor.agregar(indice, bloque.text, rango.rowIndex + offset, rango.columnIndex);
      }
    }
    ultimo = { id: hoja.id, nombre: hoja.name, indice };
    memoria.set(hoja.id, ultimo);
    consulta = "";
    resultados = [];
    posicion = -1;
    enviar({ tipo: "actualizado" });
    return indice.length ? "" : "La pestaña está vacía.";
  });
}

function actualizar() {
  if (actualizando) return actualizando;
  aviso = "Cargando datos de Excel…";
  informar();
  actualizando = leerHoja()
    .then(mensaje => { aviso = mensaje; })
    .catch(() => {
      aviso = ultimo
        ? "Excel no responde. Se muestran los datos de la última carga."
        : "Excel no responde. Abre el buscador de nuevo cuando se recupere la conexión.";
    })
    .finally(() => {
      actualizando = undefined;
      estado.textContent = aviso || "Buscador activo en " + ultimo.nombre + ".";
      informar();
    });
  return actualizando;
}

async function seleccionar(celda) {
  const hojaId = ultimo.id;
  try {
    await Excel.run(async context => {
      const hoja = context.workbook.worksheets.getItem(hojaId);
      hoja.activate();
      hoja.getRange(celda).select();
      await context.sync();
    });
  } catch {
    enviar({ tipo: "aviso", mensaje: "Excel no pudo seleccionar " + celda + ". La referencia sigue disponible." });
  }
}

function procesar(evento) {
  let mensaje;
  try { mensaje = JSON.parse(evento.message); } catch { return; }

  if (mensaje.tipo === "listo") {
    informar();
    void actualizar();
    return;
  }
  if (mensaje.tipo === "cerrar") {
    dialogo?.close();
    dialogo = undefined;
    return;
  }
  if (!ultimo) return;
  if (mensaje.tipo === "ir") {
    const entrada = resultados[mensaje.indice];
    if (entrada) void seleccionar(entrada.celda);
    return;
  }
  if (!["todos", "siguiente", "pagina"].includes(mensaje.tipo)) return;

  const nuevaConsulta = Motor.clave(mensaje.texto);
  if (nuevaConsulta !== consulta) {
    consulta = nuevaConsulta;
    resultados = Motor.buscar(ultimo.indice, mensaje.texto);
    posicion = -1;
  }
  if (mensaje.tipo === "siguiente") {
    if (resultados.length) {
      posicion = (posicion + 1) % resultados.length;
      void seleccionar(resultados[posicion].celda);
    }
    const entrada = resultados[posicion];
    enviar({ tipo: "resultados", total: resultados.length, pagina: posicion,
      filas: entrada ? [{ celda: entrada.celda, texto: entrada.texto }] : [], siguiente: true });
    return;
  }

  const pagina = Math.max(0, Math.min(Number(mensaje.pagina) || 0, Math.ceil(resultados.length / 50) - 1));
  const filas = resultados.slice(pagina * 50, pagina * 50 + 50).map(({ celda, texto }) => ({ celda, texto }));
  enviar({ tipo: "resultados", total: resultados.length, pagina, filas });
}

function abrirBuscador() {
  if (dialogo || abriendo) return;
  abriendo = true;
  const url = new URL("buscar.html", location.href);
  Office.context.ui.displayDialogAsync(url.href, { height: 55, width: 38, displayInIframe: true }, resultado => {
    abriendo = false;
    if (resultado.status !== Office.AsyncResultStatus.Succeeded) {
      void Office.addin.showAsTaskpane().catch(() => {});
      estado.textContent = "Excel no pudo abrir el buscador. Intenta desde el panel.";
      return;
    }
    dialogo = resultado.value;
    dialogo.addEventHandler(Office.EventType.DialogMessageReceived, procesar);
    dialogo.addEventHandler(Office.EventType.DialogEventReceived, () => { dialogo = undefined; });
  });
}

Office.actions.associate("AbrirBuscador", abrirBuscador);
Office.onReady(({ host }) => {
  if (host !== Office.HostType.Excel) return;
  estado.textContent = "Listo para activar.";
  activar.disabled = false;
  abrir.disabled = false;
  abrir.addEventListener("click", abrirBuscador);
  activar.addEventListener("click", async () => {
    activar.disabled = true;
    try {
      await actualizar();
      if (ultimo) await Office.addin.hide();
    } catch {
      estado.textContent = "Excel no pudo ocultar el panel. Puedes abrir el buscador desde aquí.";
    } finally {
      activar.disabled = false;
    }
  });
});
