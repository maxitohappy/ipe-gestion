// Resumen: cantidad de empresas (total, con memos, con devoluciones, pendientes) y listado de las pendientes.
(function (root, factory) {
  const fmt = typeof require === 'function' ? require('./format.js') : root.IPE.format;
  const api = factory(fmt);
  if (typeof module === 'object' && module.exports) module.exports = api;
  else (root.IPE = root.IPE || {}).resumen = api;
})(typeof self !== 'undefined' ? self : this, function (fmt) {
  const nombre = (s) => String(s ?? '').replace(/\s+/g, ' ').trim().toUpperCase();

  const GESTIONADAS = new Set(['APLICAR', 'DEVOLVER', 'FINALIZADO']);

  /**
   * Empresas (total) se cuentan por razón social sin los registros FINALIZADO. Las "pendientes" se agrupan por
   * RUT y son las que tienen algún ingreso cuya gestión del mes no dice APLICAR, DEVOLVER ni FINALIZADO.
   * El listado incluye solo esos ingresos, con su categoría (bandera).
   */
  function compute(rows, memoGroups, devGroups, hoy = new Date()) {
    const vigentes = rows.filter((r) => r.categoria !== 'FINALIZADO');
    const total = new Set(vigentes.map((r) => nombre(r.razon)));
    const enMemos = new Set(memoGroups.map((g) => nombre(g.razon)));
    const enDev = new Set(devGroups.map((g) => nombre(g.razon)));
    const pendientesRows = vigentes.filter((r) => !GESTIONADAS.has(r.categoria));
    const pendientes = new Set(pendientesRows.map((r) => String(r.rut ?? '').trim() || nombre(r.razon)));
    return {
      empresasTotal: total.size,
      empresasMemos: enMemos.size,
      empresasDevoluciones: enDev.size,
      empresasPendientes: pendientes.size,
      listado: pendientesRows.map((r) => ({ ...r, bandera: fmt.bandera(r.fecha, hoy) })),
    };
  }

  return { compute };
});
