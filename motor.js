"use strict";

const Motor = (() => {
  function normalizar(texto) {
    return String(texto).toLowerCase().normalize("NFD")
      .replace(/n\u0303/g, "ñ").replace(/\p{M}/gu, "")
      .replace(/[\u200B-\u200D\uFEFF]/g, "").replace(/\s+/gu, " ").trim();
  }

  function clave(texto) {
    const normal = normalizar(texto);
    return /\d/.test(normal) && /^[a-z0-9\s\p{Pd}]+$/u.test(normal)
      ? normal.replace(/[\s\p{Pd}]/gu, "")
      : normal.replace(/ /g, "");
  }

  function mensual(nombre) {
    return /^(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre) \d{4}$/.test(normalizar(nombre));
  }

  function direccion(fila, columna) {
    let letras = "";
    for (let n = columna + 1; n > 0; n = Math.floor((n - 1) / 26)) {
      letras = String.fromCharCode(65 + (n - 1) % 26) + letras;
    }
    return letras + (fila + 1);
  }

  function agregar(indice, matriz, fila, columna) {
    matriz.forEach((celdas, y) => celdas.forEach((texto, x) => {
      const buscable = clave(texto);
      if (buscable) indice.push({ texto, buscable, celda: direccion(fila + y, columna + x) });
    }));
  }

  function buscar(indice, consulta) {
    const buscable = clave(consulta);
    return buscable ? indice.filter(entrada => entrada.buscable.includes(buscable)) : [];
  }

  return { clave, mensual, direccion, agregar, buscar };
})();
if (typeof module !== "undefined") module.exports = Motor;
