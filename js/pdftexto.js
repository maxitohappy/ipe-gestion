// Lector mínimo de PDF: extrae el texto (con su posición en la página) y las imágenes, sin bibliotecas externas.
// Pensado para los PDF de las carpetas de IPE: informes de deuda (Oracle Reports), devengos (iText), correos
// impresos desde el navegador (Skia) y memos de Word. La descompresión se inyecta: DecompressionStream en el
// navegador y zlib en las pruebas.
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else (root.IPE = root.IPE || {}).pdfTexto = api;
})(typeof self !== 'undefined' ? self : this, function () {
  // ---------- valores PDF ----------
  const BLANCO = new Set([0x00, 0x09, 0x0a, 0x0c, 0x0d, 0x20]);
  const DELIM = new Set('()<>[]{}/%'.split('').map((c) => c.charCodeAt(0)));
  const esBlanco = (c) => BLANCO.has(c);

  function aTexto(bytes) {
    let s = '';
    for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return s;
  }

  /** Lector de valores PDF sobre una cadena latin1 (un carácter por byte). */
  function Lexer(s, pos = 0) {
    this.s = s;
    this.i = pos;
  }
  Lexer.prototype.saltar = function () {
    const s = this.s;
    for (;;) {
      while (this.i < s.length && esBlanco(s.charCodeAt(this.i))) this.i++;
      if (s[this.i] === '%') { while (this.i < s.length && s[this.i] !== '\n' && s[this.i] !== '\r') this.i++; continue; }
      return;
    }
  };
  Lexer.prototype.palabra = function () {
    const s = this.s;
    const ini = this.i;
    while (this.i < s.length && !esBlanco(s.charCodeAt(this.i)) && !DELIM.has(s.charCodeAt(this.i))) this.i++;
    return s.slice(ini, this.i);
  };
  Lexer.prototype.literal = function () {
    const s = this.s;
    let out = '';
    let nivel = 1;
    this.i++;
    while (this.i < s.length) {
      const c = s[this.i++];
      if (c === '\\') {
        const n = s[this.i++];
        if (n === 'n') out += '\n';
        else if (n === 'r') out += '\r';
        else if (n === 't') out += '\t';
        else if (n === 'b') out += '\b';
        else if (n === 'f') out += '\f';
        else if (n === '\r') { if (s[this.i] === '\n') this.i++; }
        else if (n === '\n') { /* continuación de línea */ }
        else if (n >= '0' && n <= '7') {
          let oct = n;
          while (oct.length < 3 && s[this.i] >= '0' && s[this.i] <= '7') oct += s[this.i++];
          out += String.fromCharCode(parseInt(oct, 8) & 0xff);
        } else out += n;
      } else if (c === '(') { nivel++; out += c; }
      else if (c === ')') { if (--nivel === 0) break; out += c; }
      else out += c;
    }
    return { str: out };
  };
  Lexer.prototype.hex = function () {
    const fin = this.s.indexOf('>', this.i);
    let h = this.s.slice(this.i + 1, fin).replace(/[^0-9a-fA-F]/g, '');
    this.i = fin + 1;
    if (h.length % 2) h += '0';
    let out = '';
    for (let k = 0; k < h.length; k += 2) out += String.fromCharCode(parseInt(h.substr(k, 2), 16));
    return { str: out };
  };
  /** Un valor: número, nombre, cadena, arreglo, diccionario, referencia (N G R) u operador (en flujos de contenido). */
  Lexer.prototype.valor = function () {
    this.saltar();
    const s = this.s;
    const c = s[this.i];
    if (c === undefined) return undefined;
    if (c === '/') { this.i++; return { name: this.palabra() }; }
    if (c === '(') return this.literal();
    if (c === '<' && s[this.i + 1] === '<') {
      this.i += 2;
      const d = {};
      for (;;) {
        this.saltar();
        if (s[this.i] === '>' && s[this.i + 1] === '>') { this.i += 2; return d; }
        if (this.i >= s.length) return d;
        const k = this.valor();
        const v = this.valor();
        if (k && k.name !== undefined) d[k.name] = v;
      }
    }
    if (c === '<') return this.hex();
    if (c === '[') {
      this.i++;
      const a = [];
      for (;;) {
        this.saltar();
        if (s[this.i] === ']') { this.i++; return a; }
        if (this.i >= s.length) return a;
        a.push(this.valor());
      }
    }
    if (c === ']' || c === '>' || c === ')' || c === '{' || c === '}') { this.i++; return { op: c }; }
    const w = this.palabra();
    if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(w)) {
      // ¿Referencia "N G R"?
      if (/^\d+$/.test(w)) {
        const guardado = this.i;
        const m = /^\s+(\d+)\s+R(?![A-Za-z])/.exec(s.slice(this.i, this.i + 24));
        if (m) { this.i += m[0].length; return { ref: Number(w) }; }
        this.i = guardado;
      }
      return Number(w);
    }
    if (w === 'true') return true;
    if (w === 'false') return false;
    if (w === 'null') return null;
    if (!w) { this.i++; return { op: c }; }
    return { op: w };
  };

  // ---------- documento ----------
  /**
   * Abre un PDF. `bytes`: Uint8Array. `inflate(bytes)`: Promise<Uint8Array> (zlib/deflate).
   * Devuelve { paginas: [{ items: [{ str, x, y, size }], imagenes: [numero de objeto] }], imagen(num) }.
   */
  async function abrir(bytes, inflate) {
    const s = aTexto(bytes);
    const objetos = new Map();
    const re = /(\d+)\s+(\d+)\s+obj\b/g;
    let m;
    while ((m = re.exec(s))) {
      const lx = new Lexer(s, m.index + m[0].length);
      let valor;
      try { valor = lx.valor(); } catch (e) { continue; }
      const obj = { valor };
      lx.saltar();
      if (s.startsWith('stream', lx.i)) {
        let ini = lx.i + 6;
        if (s[ini] === '\r') ini++;
        if (s[ini] === '\n') ini++;
        obj.ini = ini;
        obj.finBusqueda = s.indexOf('endstream', ini);
      }
      objetos.set(Number(m[1]), obj);
      if (obj.finBusqueda > 0) re.lastIndex = obj.finBusqueda;
    }

    const resolver = (v) => {
      let n = 0;
      while (v && v.ref !== undefined && n++ < 20) v = (objetos.get(v.ref) || {}).valor;
      return v;
    };
    const nombre = (v) => { const r = resolver(v); return r && r.name; };
    const cache = new Map();
    /** Bytes del flujo de un objeto, ya descomprimido si es FlateDecode (null si usa otro filtro). */
    async function flujo(num, crudo = false) {
      const clave = `${num}|${crudo}`;
      if (cache.has(clave)) return cache.get(clave);
      const o = objetos.get(num);
      if (!o || o.ini === undefined) return null;
      const largo = resolver(o.valor.Length);
      let fin = typeof largo === 'number' ? o.ini + largo : o.finBusqueda;
      if (fin > o.finBusqueda && o.finBusqueda > 0) fin = o.finBusqueda;
      let datos = bytes.subarray(o.ini, fin);
      const filtros = [].concat(resolver(o.valor.Filter) || []).map((f) => resolver(f).name);
      if (!crudo) {
        for (const f of filtros) {
          if (f === 'FlateDecode') datos = await inflate(datos);
          else if (f === 'ASCII85Decode') datos = ascii85(datos);
          else if (f === 'ASCIIHexDecode') datos = asciiHex(datos);
          else { datos = null; break; }
        }
      }
      cache.set(clave, datos);
      return datos;
    }

    // Objetos dentro de flujos de objetos (PDF 1.5+).
    for (const [num, o] of [...objetos]) {
      if (nombre(o.valor && o.valor.Type) !== 'ObjStm') continue;
      const datos = await flujo(num);
      if (!datos) continue;
      const t = aTexto(datos);
      const n = resolver(o.valor.N);
      const primero = resolver(o.valor.First);
      const cab = t.slice(0, primero).trim().split(/\s+/).map(Number);
      for (let k = 0; k < n; k++) {
        const lx = new Lexer(t, primero + cab[2 * k + 1]);
        if (!objetos.has(cab[2 * k])) objetos.set(cab[2 * k], { valor: lx.valor() });
      }
    }

    const fuentes = new Map();
    async function fuente(ref) {
      const clave = ref && ref.ref !== undefined ? ref.ref : ref;
      if (fuentes.has(clave)) return fuentes.get(clave);
      const f = resolver(ref) || {};
      const sub = nombre(f.Subtype);
      const info = { dosBytes: sub === 'Type0', unicode: null, anchos: null, primero: 0, anchoDef: sub === 'Type0' ? 1000 : 0, cid: {} };
      if (f.ToUnicode) {
        const datos = await flujo(f.ToUnicode.ref);
        if (datos) info.unicode = leerCMap(aTexto(datos));
      }
      if (sub === 'Type0') {
        const desc = resolver((resolver(f.DescendantFonts) || [])[0]) || {};
        if (typeof resolver(desc.DW) === 'number') info.anchoDef = resolver(desc.DW);
        const w = resolver(desc.W) || [];
        for (let k = 0; k < w.length;) {
          const a = resolver(w[k]);
          const b = resolver(w[k + 1]);
          if (Array.isArray(b)) { b.forEach((x, j) => { info.cid[a + j] = resolver(x); }); k += 2; }
          else { const ancho = resolver(w[k + 2]); for (let c = a; c <= b; c++) info.cid[c] = ancho; k += 3; }
        }
      } else {
        info.anchos = (resolver(f.Widths) || []).map(resolver);
        info.primero = resolver(f.FirstChar) || 0;
        if (!info.anchos.length) info.anchoDef = 500; // fuentes estándar sin anchos: aproximación
      }
      fuentes.set(clave, info);
      return info;
    }

    const paginas = [];
    const raiz = resolver([...objetos.values()].map((o) => o.valor).find((v) => v && nombre(v.Type) === 'Catalog'));
    const recorrer = (nodo, heredado, vistos) => {
      const n = resolver(nodo);
      if (!n || vistos.has(n)) return;
      vistos.add(n);
      const recursos = n.Resources || heredado;
      if (nombre(n.Type) === 'Page' || (!n.Kids && n.Contents)) paginas.push({ nodo: n, recursos });
      else (resolver(n.Kids) || []).forEach((k) => recorrer(k, recursos, vistos));
    };
    if (raiz && raiz.Pages) recorrer(raiz.Pages, null, new Set());
    else [...objetos.values()].forEach((o) => { if (o.valor && nombre(o.valor.Type) === 'Page') paginas.push({ nodo: o.valor, recursos: o.valor.Resources }); });

    const salida = [];
    for (const p of paginas) {
      const pagina = { items: [], imagenes: [] };
      // /Contents es una referencia a un flujo o un arreglo de referencias (que puede venir referenciado).
      const c0 = p.nodo.Contents;
      const contenidos = c0 && c0.ref !== undefined && Array.isArray(resolver(c0)) ? resolver(c0) : [].concat(c0 || []);
      const partes = [];
      for (const c of contenidos) {
        const d = c && c.ref !== undefined ? await flujo(c.ref) : null;
        if (d) partes.push(aTexto(d));
      }
      await interpretar(partes.join('\n'), resolver(p.recursos) || {}, [1, 0, 0, 1, 0, 0], pagina, 0);
      salida.push(pagina);
    }

    async function interpretar(texto, recursos, ctmInicial, pagina, nivel) {
      const lx = new Lexer(texto);
      const ops = [];
      let ctm = ctmInicial.slice();
      const pila = [];
      let tm = [1, 0, 0, 1, 0, 0];
      let tlm = tm.slice();
      let f = null;
      let size = 1;
      let tc = 0;
      let tw = 0;
      let th = 1;
      let tl = 0;
      const fuentesRec = resolver(recursos.Font) || {};
      const xobjs = resolver(recursos.XObject) || {};
      const mover = (tx, ty) => { tlm = mult([1, 0, 0, 1, tx, ty], tlm); tm = tlm.slice(); };
      const mostrar = (cad) => {
        if (!f) return;
        const pos = mult(tm, ctm);
        const { texto: t, ancho } = decodificar(cad, f, size, tc, tw);
        if (t) pagina.items.push({ str: t, x: pos[4], y: pos[5], size: Math.abs(size * Math.hypot(pos[2], pos[3])) || size, fin: mult([1, 0, 0, 1, ancho * th, 0], mult(tm, ctm))[4] });
        tm = mult([1, 0, 0, 1, ancho * th, 0], tm);
      };
      for (;;) {
        let v;
        try { v = lx.valor(); } catch (e) { break; }
        if (v === undefined) break;
        if (!v || v.op === undefined || ['[', ']', '<', '>', '(', ')', '{', '}'].includes(v.op)) { ops.push(v); continue; }
        const op = v.op;
        const a = ops.splice(0);
        switch (op) {
          case 'q': pila.push(ctm.slice()); break;
          case 'Q': ctm = pila.pop() || ctm; break;
          case 'cm': ctm = mult(a.map(Number), ctm); break;
          case 'BT': tm = [1, 0, 0, 1, 0, 0]; tlm = tm.slice(); break;
          case 'Tf': {
            const ref = fuentesRec[a[0] && a[0].name];
            f = ref ? await fuente(ref) : null;
            size = Number(a[1]) || 1;
            break;
          }
          case 'Tc': tc = Number(a[0]) || 0; break;
          case 'Tw': tw = Number(a[0]) || 0; break;
          case 'Tz': th = (Number(a[0]) || 100) / 100; break;
          case 'TL': tl = Number(a[0]) || 0; break;
          case 'Td': mover(Number(a[0]), Number(a[1])); break;
          case 'TD': tl = -Number(a[1]); mover(Number(a[0]), Number(a[1])); break;
          case 'Tm': tlm = a.slice(0, 6).map(Number); tm = tlm.slice(); break;
          case 'T*': mover(0, -tl); break;
          case 'Tj': if (a[0] && a[0].str !== undefined) mostrar(a[0].str); break;
          case "'": mover(0, -tl); if (a[0]) mostrar(a[0].str); break;
          case '"': tw = Number(a[0]); tc = Number(a[1]); mover(0, -tl); if (a[2]) mostrar(a[2].str); break;
          case 'TJ': {
            const arr = Array.isArray(a[0]) ? a[0] : [];
            for (const e of arr) {
              if (e && e.str !== undefined) mostrar(e.str);
              else if (typeof e === 'number') tm = mult([1, 0, 0, 1, (-e / 1000) * size * th, 0], tm);
            }
            break;
          }
          case 'BI': {
            const fin = texto.indexOf('EI', lx.i);
            lx.i = fin < 0 ? texto.length : fin + 2;
            break;
          }
          case 'Do': {
            const ref = xobjs[a[0] && a[0].name];
            const x = resolver(ref);
            if (!x || !ref || ref.ref === undefined) break;
            const sub = nombre(x.Subtype);
            if (sub === 'Image') pagina.imagenes.push({ num: ref.ref, ancho: Math.hypot(ctm[0], ctm[1]), alto: Math.hypot(ctm[2], ctm[3]), y: ctm[5] });
            else if (sub === 'Form' && nivel < 8) {
              const d = await flujo(ref.ref);
              const mat = (resolver(x.Matrix) || [1, 0, 0, 1, 0, 0]).map(resolver);
              if (d) await interpretar(aTexto(d), resolver(x.Resources) || recursos, mult(mat, ctm), pagina, nivel + 1);
            }
            break;
          }
          default: break;
        }
      }
    }

    /** Datos de una imagen: { ancho, alto, filtro ('DCTDecode' = JPEG), componentes, bits, datos, mascara }. */
    async function imagen(num) {
      const o = objetos.get(num);
      if (!o) return null;
      const d = o.valor;
      const filtros = [].concat(resolver(d.Filter) || []).map((x) => resolver(x).name);
      const jpeg = filtros[filtros.length - 1] === 'DCTDecode';
      let datos;
      if (jpeg) {
        datos = await flujo(num, true);
        // Flate + DCT: se descomprime solo la primera capa.
        if (filtros.length > 1) datos = await inflate(datos);
      } else datos = await flujo(num);
      let cs = resolver(d.ColorSpace);
      let componentes = 3;
      const nom = cs && (cs.name || (Array.isArray(cs) && resolver(cs[0]).name));
      if (nom === 'DeviceGray' || nom === 'CalGray') componentes = 1;
      else if (nom === 'DeviceCMYK') componentes = 4;
      else if (nom === 'ICCBased') componentes = resolver((resolver(cs[1]) || {}).N) || 3;
      else if (nom === 'Indexed') componentes = 0; // no se convierte
      return {
        ancho: resolver(d.Width), alto: resolver(d.Height), filtro: jpeg ? 'DCTDecode' : filtros[0] || '',
        componentes, bits: resolver(d.BitsPerComponent) || 8, datos,
        mascara: d.SMask && d.SMask.ref !== undefined ? d.SMask.ref : null,
      };
    }

    return { paginas: salida, imagen };
  }

  function ascii85(bytes) {
    const s = aTexto(bytes).replace(/^\s*<~/, '').replace(/~>[\s\S]*$/, '').replace(/\s+/g, '');
    const out = [];
    let grupo = [];
    for (const c of s) {
      if (c === 'z' && !grupo.length) { out.push(0, 0, 0, 0); continue; }
      grupo.push(c.charCodeAt(0) - 33);
      if (grupo.length === 5) {
        const n = grupo.reduce((acc, d) => acc * 85 + d, 0);
        out.push((n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255);
        grupo = [];
      }
    }
    if (grupo.length) {
      const faltan = 5 - grupo.length;
      while (grupo.length < 5) grupo.push(84);
      const n = grupo.reduce((acc, d) => acc * 85 + d, 0);
      out.push(...[(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255].slice(0, 4 - faltan));
    }
    return new Uint8Array(out);
  }

  function asciiHex(bytes) {
    let h = aTexto(bytes).replace(/>[\s\S]*$/, '').replace(/[^0-9a-fA-F]/g, '');
    if (h.length % 2) h += '0';
    const out = new Uint8Array(h.length / 2);
    for (let k = 0; k < out.length; k++) out[k] = parseInt(h.substr(2 * k, 2), 16);
    return out;
  }

  function mult(a, b) {
    return [
      a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
      a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
      a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5],
    ];
  }

  // Windows-1252 en 0x80–0x9F (el resto coincide con Latin-1).
  const CP1252 = { 0x80: '€', 0x82: '‚', 0x83: 'ƒ', 0x84: '„', 0x85: '…', 0x86: '†', 0x87: '‡', 0x88: 'ˆ', 0x89: '‰', 0x8a: 'Š', 0x8b: '‹', 0x8c: 'Œ', 0x8e: 'Ž', 0x91: '‘', 0x92: '’', 0x93: '“', 0x94: '”', 0x95: '•', 0x96: '–', 0x97: '—', 0x98: '˜', 0x99: '™', 0x9a: 'š', 0x9b: '›', 0x9c: 'œ', 0x9e: 'ž', 0x9f: 'Ÿ' };

  function decodificar(cad, f, size, tc, tw) {
    let texto = '';
    let ancho = 0;
    const paso = f.dosBytes ? 2 : 1;
    for (let k = 0; k + paso <= cad.length; k += paso) {
      const code = paso === 2 ? (cad.charCodeAt(k) << 8) | cad.charCodeAt(k + 1) : cad.charCodeAt(k);
      let ch;
      if (f.unicode && f.unicode.has(code)) ch = f.unicode.get(code);
      else if (paso === 2) ch = '';
      else ch = CP1252[code] || String.fromCharCode(code);
      texto += ch;
      const w = paso === 2 ? (f.cid[code] ?? f.anchoDef) : (f.anchos && f.anchos[code - f.primero]) || f.anchoDef;
      ancho += (w / 1000) * size + tc + (paso === 1 && code === 32 ? tw : 0);
    }
    return { texto, ancho };
  }

  /** ToUnicode: código → texto (bfchar y bfrange). */
  function leerCMap(t) {
    const map = new Map();
    const u16 = (h) => {
      let out = '';
      for (let k = 0; k + 4 <= h.length; k += 4) out += String.fromCharCode(parseInt(h.substr(k, 4), 16));
      return out;
    };
    for (const bloque of t.match(/beginbfchar([\s\S]*?)endbfchar/g) || []) {
      const re = /<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]*)>/g;
      let m;
      while ((m = re.exec(bloque))) map.set(parseInt(m[1], 16), u16(m[2]));
    }
    for (const bloque of t.match(/beginbfrange([\s\S]*?)endbfrange/g) || []) {
      const re = /<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*(?:<([0-9a-fA-F]+)>|\[([^\]]*)\])/g;
      let m;
      while ((m = re.exec(bloque))) {
        const lo = parseInt(m[1], 16);
        const hi = parseInt(m[2], 16);
        if (m[3] !== undefined) {
          const base = u16(m[3]);
          const ult = base.charCodeAt(base.length - 1);
          for (let c = lo; c <= hi && c - lo < 65536; c++) map.set(c, base.slice(0, -1) + String.fromCharCode(ult + (c - lo)));
        } else {
          const lista = m[4].match(/<([0-9a-fA-F]*)>/g) || [];
          lista.forEach((h, j) => map.set(lo + j, u16(h.slice(1, -1))));
        }
      }
    }
    return map;
  }

  /**
   * Agrupa los textos de una página en líneas (de arriba hacia abajo), uniendo con espacio los trozos separados.
   * Devuelve [{ y, texto, items }].
   */
  function lineas(pagina) {
    const items = pagina.items.filter((it) => it.str.trim());
    const grupos = [];
    for (const it of [...items].sort((a, b) => b.y - a.y)) {
      const tol = Math.max(2, it.size * 0.4);
      const g = grupos.find((x) => Math.abs(x.y - it.y) <= tol);
      if (g) g.items.push(it);
      else grupos.push({ y: it.y, items: [it] });
    }
    return grupos.sort((a, b) => b.y - a.y).map((g) => {
      const orden = g.items.sort((a, b) => a.x - b.x);
      let texto = '';
      let fin = null;
      for (const it of orden) {
        const hueco = fin === null ? 0 : it.x - fin;
        if (texto && (hueco > it.size * 0.18 || fin === null) && !/\s$/.test(texto) && !/^\s/.test(it.str)) texto += ' ';
        texto += it.str;
        fin = it.fin;
      }
      return { y: g.y, texto: texto.replace(/\s+/g, ' ').trim(), items: orden };
    });
  }

  return { abrir, lineas, leerCMap };
});
