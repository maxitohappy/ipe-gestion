// Lectura con Claude de imágenes, PDF y tablas (correos, devengos, Mayor Aux, informes de deuda), a través del backend en Apps Script (backend/Code.gs).
(function () {
  // URL pública del backend. No es un secreto: la clave de Anthropic vive en las Propiedades del script.
  const BACKEND_URL = 'https://script.google.com/macros/s/AKfycbzL6d-iHn-tQPL1BPup5nrdl2A9CHpZH0_d3cQNWl3JyjMZ0iSNt0D3vIlRsfrpUVJ6/exec';
  const MAX_PDF = 4 * 1024 * 1024;
  const MAX_TEXTO = 200000;
  const MAX_LADO = 2000; // px; se reduce solo si es muy grande, para que el texto pequeño de las tablas siga legible

  async function prepararImagen(archivo) {
    if (!archivo.type.startsWith('image/')) throw new Error('Formato no permitido. Usa una imagen JPG o PNG, o un PDF.');
    const bitmap = await createImageBitmap(archivo);
    const escala = Math.min(1, MAX_LADO / Math.max(bitmap.width, bitmap.height));
    const lienzo = document.createElement('canvas');
    lienzo.width = Math.round(bitmap.width * escala);
    lienzo.height = Math.round(bitmap.height * escala);
    const ctx = lienzo.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, lienzo.width, lienzo.height);
    ctx.drawImage(bitmap, 0, 0, lienzo.width, lienzo.height);
    return lienzo.toDataURL('image/jpeg', 0.92);
  }

  async function enviar(cuerpo) {
    let j;
    try {
      const r = await fetch(BACKEND_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(cuerpo),
      });
      j = await r.json();
    } catch (err) {
      throw new Error('No se pudo conectar con el servicio de lectura. Revisa tu conexión a internet o que el servicio esté habilitado (backend/LEEME.md). Puedes completar los datos a mano.');
    }
    if (!j.ok) throw new Error(j.error || 'Error desconocido');
    return j.datos;
  }

  const base64 = (buf) => {
    const bytes = new Uint8Array(buf);
    let bin = '';
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  };

  /**
   * accion: 'leer_documentos', 'leer_banco', 'leer_mayor', 'leer_devengo' o 'leer_informe_deuda'.
   * archivo: imagen o PDF. Devuelve { datos, imagen } (imagen: data URL para mostrarla junto a lo leído; null si es PDF).
   */
  async function leer(accion, archivo) {
    if (archivo.type === 'application/pdf' || /\.pdf$/i.test(archivo.name || '')) {
      if (archivo.size > MAX_PDF) throw new Error('El PDF es demasiado grande para leerlo (máx. 4 MB). Sube solo las páginas necesarias o una imagen.');
      const datos = await enviar({ accion, tipo: 'application/pdf', datos: base64(await archivo.arrayBuffer()) });
      return { datos, imagen: null };
    }
    const imagen = await prepararImagen(archivo);
    const datos = await enviar({ accion, tipo: 'image/jpeg', datos: imagen.split(',')[1] });
    return { datos, imagen };
  }

  /** Lee un texto (tabla de Excel o texto de un PDF). */
  async function leerTexto(accion, texto) {
    return { datos: await enviar({ accion, tipo: 'text/plain', datos: String(texto).slice(0, MAX_TEXTO) }), imagen: null };
  }

  (window.IPE = window.IPE || {}).lectura = { leer, leerTexto };
})();
