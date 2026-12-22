// Navegación entre vistas: Inicio › Sección › Opción. La vista se guarda en la URL (#ingresos/aplicaciones),
// así funcionan el botón "atrás" del navegador y los enlaces directos.
(function (root) {
  const VISTAS = {
    inicio: { titulo: 'Inicio' },
    ingresos: { titulo: 'Gestión de ingresos', padre: 'inicio' },
    'ingresos/aplicaciones': { titulo: 'Gestión del mes: aplicaciones y devoluciones', padre: 'ingresos' },
    'ingresos/carpetas': { titulo: 'Carpetas externas', padre: 'ingresos' },
    'ingresos/carpetas/aplicaciones': { titulo: 'Aplicaciones', padre: 'ingresos/carpetas' },
    'ingresos/carpetas/devoluciones': { titulo: 'Devoluciones', padre: 'ingresos/carpetas' },
    ventas: { titulo: 'Ventas', padre: 'inicio' },
  };

  // Rutas antiguas que ahora son parte de otra vista.
  const ALIAS = { 'ingresos/actualizar': 'ingresos/aplicaciones' };

  function actual() {
    const h = decodeURIComponent(location.hash.replace(/^#\/?/, ''));
    const v = ALIAS[h] || h;
    return VISTAS[v] ? v : 'inicio';
  }

  function mostrar() {
    const v = actual();
    document.querySelectorAll('.vista').forEach((el) => { el.hidden = el.dataset.vista !== v; });
    const cadena = [];
    for (let k = v; k; k = VISTAS[k].padre) cadena.unshift(k);
    document.getElementById('migas').innerHTML = cadena.length > 1
      ? cadena.map((k, i) => (i === cadena.length - 1
        ? `<span aria-current="page">${VISTAS[k].titulo}</span>`
        : `<a href="#${k}">${VISTAS[k].titulo}</a>`)).join(' <span class="sep">›</span> ')
      : '';
    document.title = v === 'inicio' ? 'Gestión IPE' : `${VISTAS[v].titulo} — Gestión IPE`;
    window.scrollTo(0, 0);
    window.dispatchEvent(new CustomEvent('ipe:vista', { detail: v }));
  }

  function ir(v) {
    if (actual() === v) mostrar();
    else location.hash = v;
  }

  root.Navegacion = { ir, actual };
  window.addEventListener('hashchange', mostrar);
  mostrar();
})(window);
