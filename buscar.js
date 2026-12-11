"use strict";

const elemento = id => document.getElementById(id);
const texto = elemento("texto");
const estado = elemento("estado");
const lista = elemento("resultados");
let pagina = 0;
let aviso = "";
let listo = false;
let ultimaBusqueda;
let esSiguiente = false;

function enviar(tipo, extra = {}) {
  Office.context.ui.messageParent(JSON.stringify({ tipo, ...extra }));
}

function pedir(tipo, numero = 0) {
  if (!listo || !texto.value.trim()) {
    texto.focus();
    return;
  }
  ultimaBusqueda = tipo === "siguiente" ? tipo : "todos";
  enviar(tipo, { texto: texto.value, pagina: numero });
}

function mostrar(datos) {
  pagina = datos.pagina;
  esSiguiente = Boolean(datos.siguiente);
  const inicio = esSiguiente ? pagina : pagina * 50;
  lista.replaceChildren();
  datos.filas.forEach(({ celda, texto: contenido }, indice) => {
    const fila = document.createElement("li");
    const boton = document.createElement("button");
    boton.type = "button";
    boton.className = "resultado";
    const referencia = document.createElement("strong");
    referencia.textContent = celda;
    boton.append(referencia, document.createTextNode(contenido));
    boton.addEventListener("click", () => enviar("ir", { indice: inicio + indice }));
    fila.append(boton);
    lista.append(fila);
  });
  elemento("navegacion").hidden = esSiguiente || datos.total <= 50;
  elemento("anterior").disabled = pagina === 0;
  elemento("mas").disabled = inicio + datos.filas.length >= datos.total;
  const mensaje = !datos.total ? "Sin coincidencias."
    : esSiguiente ? "Coincidencia " + (inicio + 1) + " de " + datos.total + "."
    : "Coincidencias " + (inicio + 1) + " a " + (inicio + datos.filas.length) + " de " + datos.total + ".";
  estado.textContent = [mensaje, aviso].filter(Boolean).join(" ");
  if (!esSiguiente) lista.querySelector("button")?.focus();
  else texto.focus();
}

Office.onReady(() => {
  Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, evento => {
    const datos = JSON.parse(evento.message);
    if (datos.tipo === "estado") {
      aviso = datos.aviso;
      listo = datos.listo;
      elemento("hoja").textContent = datos.hoja || "";
      elemento("siguiente").disabled = !listo;
      elemento("todos").disabled = !listo;
      estado.textContent = aviso || "Escribe el texto que quieres encontrar.";
    }
    if (datos.tipo === "resultados") mostrar(datos);
    if (datos.tipo === "aviso") estado.textContent = datos.mensaje;
    if (datos.tipo === "actualizado" && ultimaBusqueda) pedir("todos");
  }, resultado => {
    if (resultado.status === Office.AsyncResultStatus.Succeeded) enviar("listo");
    else estado.textContent = "Excel no pudo conectar la ventana de búsqueda.";
  });
  document.addEventListener("keydown", evento => {
    if (evento.key === "Escape") enviar("cerrar");
  });
  elemento("cerrar").addEventListener("click", () => enviar("cerrar"));
  elemento("formulario").addEventListener("submit", evento => {
    evento.preventDefault();
    pedir("siguiente");
  });
  elemento("todos").addEventListener("click", () => pedir("todos"));
  elemento("anterior").addEventListener("click", () => pedir("pagina", pagina - 1));
  elemento("mas").addEventListener("click", () => pedir("pagina", pagina + 1));
  texto.addEventListener("input", () => {
    ultimaBusqueda = undefined;
    lista.replaceChildren();
    elemento("navegacion").hidden = true;
    estado.textContent = aviso;
  });
  texto.focus();
});
