/* ============================================================
   MotorBrowser.js
   Comparacion SAE (Excel) vs Odoo (PDF) dentro del navegador.
   Sin servidor ni dependencias externas.
   ============================================================ */
(function (global) {
  'use strict';

  // ==========================================================
  //  Texto y numeros
  // ==========================================================

  // Repara texto con acentos mal codificados (por ejemplo, una "o" con
  // acento que llega partida en dos caracteres raros). Algunos archivos
  // vienen en UTF-8 pero se leen como Latin-1; si aparece el patron tipico,
  // reinterpretamos los bytes como UTF-8.
  function repararMojibake(t) {
    var s = String(t == null ? '' : t);
    if (!/[\u00C2\u00C3][\u0080-\u00BF]/.test(s)) { return s; }
    for (var i = 0; i < 2; i++) {
      if (!/[\u00C2\u00C3][\u0080-\u00BF]/.test(s)) { break; }
      var bytes = new Uint8Array(s.length);
      for (var j = 0; j < s.length; j++) {
        var c = s.charCodeAt(j);
        if (c > 255) { return s; }
        bytes[j] = c;
      }
      try {
        s = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
      } catch (e) { return s; }
    }
    return s;
  }

  function removeDiacritics(t) {
    if (t == null) { return ''; }
    return String(t).normalize('NFD').replace(/\p{Mn}/gu, '').normalize('NFC');
  }

  function textoNorm(t) {
    var n = removeDiacritics(repararMojibake(t)).toUpperCase();
    n = n.replace(/[^A-Z0-9]+/g, ' ');
    return n.replace(/\s+/g, ' ').trim();
  }

  // Direccion normalizada: sin acentos, mayusculas, sin puntuacion y con
  // espacios colapsados. Se comparan las direcciones completas
  // (calle + localidad), que es como las imprime el PDF de Odoo.
  function direccionNorm(t) {
    return textoNorm(t);
  }

  // Fecha canonica AAAA-MM-DD. El PDF usa "DD MM AAAA" y el Excel
  // "M/D/AAAA" (mes/dia/anio), por eso se indica el orden de cada lado.
  function fechaCanonica(t, orden) {
    var s = String(t == null ? '' : t).trim();
    if (s === '') { return ''; }
    var m = /^(\d{1,4})[\s\/.\-]+(\d{1,2})[\s\/.\-]+(\d{1,4})$/.exec(s);
    if (!m) { return textoNorm(s); }
    var a = parseInt(m[1], 10), b = parseInt(m[2], 10), c = parseInt(m[3], 10);
    var dia, mes, anio;
    if (m[1].length === 4) { anio = a; mes = b; dia = c; }
    else {
      anio = m[3].length <= 2 ? 2000 + c : c;
      if (orden === 'mdy') { mes = a; dia = b; }
      else { dia = a; mes = b; }
    }
    if (!(mes >= 1 && mes <= 12 && dia >= 1 && dia <= 31)) { return textoNorm(s); }
    function dos(n) { return (n < 10 ? '0' : '') + n; }
    return anio + '-' + dos(mes) + '-' + dos(dia);
  }

  var VACIAS = {};
  ('DE DEL LA EL LOS LAS Y O CON POR PARA AL EN UN UNA UNOS UNAS ' +
    'COMPUESTA COMPUESTO ENVIADO ENVIADA GR GRS GRAMOS S A E')
    .split(' ').forEach(function (p) { VACIAS[p] = 1; });

  function palabras(t) {
    var norm = textoNorm(t);
    if (!norm) { return []; }
    var out = [];
    norm.split(' ').forEach(function (p) {
      if (p && !VACIAS[p]) { out.push(p); }
    });
    return out;
  }

  // Numero en formato local (1.390,50). Port de ConvertTo-Numero.
  function convertirNumero(valor) {
    if (valor == null) { return null; }
    if (typeof valor === 'number') { return isFinite(valor) ? valor : null; }
    if (typeof valor === 'boolean') { return valor ? 1 : 0; }
    var t = String(valor).trim();
    if (t === '') { return null; }
    t = t.replace(/\s/g, '');
    if (!/^[-+]?[\d.,]+$/.test(t)) { return null; }

    var ultimoPunto = t.lastIndexOf('.');
    var ultimaComa = t.lastIndexOf(',');
    if (ultimoPunto >= 0 && ultimaComa >= 0) {
      if (ultimaComa > ultimoPunto) {
        t = t.replace(/\./g, '').replace(/,/g, '.');
      } else {
        t = t.replace(/,/g, '');
      }
    } else if (ultimaComa >= 0) {
      t = t.replace(/,/g, '.');
    } else if (ultimoPunto >= 0) {
      t = t.replace(/\./g, '');
    }
    var n = parseFloat(t);
    return isNaN(n) ? null : n;
  }

  // Port de Format-Numero (0.### con coma decimal, sin miles).
  function formatNumero(n) {
    if (n == null || n === '') { return ''; }
    var v = Number(n);
    if (!isFinite(v)) { return ''; }
    var s = v.toFixed(3).replace(/0+$/, '').replace(/\.$/, '');
    if (s === '-0') { s = '0'; }
    return s.replace('.', ',');
  }

  function testNumeroIgual(a, b) {
    if (a == null && b == null) { return true; }
    if (a == null || b == null) { return false; }
    return Math.abs(Number(a) - Number(b)) <= 0.0051;
  }

  function getCantidadPar(valor) {
    var res = { A: null, B: null, Texto: '' };
    if (valor == null) { return res; }
    if (typeof valor === 'number') {
      res.A = valor;
      res.Texto = formatNumero(valor);
      return res;
    }
    var t = String(valor).trim();
    res.Texto = t;
    if (t === '') { return res; }
    var partes = t.split('/');
    if (partes.length >= 1) { res.A = convertirNumero(partes[0]); }
    if (partes.length >= 2) { res.B = convertirNumero(partes[1]); }
    return res;
  }

  function testCantidadIgual(a, b) {
    var pa = getCantidadPar(a);
    var pb = getCantidadPar(b);
    return testNumeroIgual(pa.A, pb.A) && testNumeroIgual(pa.B, pb.B);
  }

  function getCantidadItem(item) {
    var a = null, b = null;
    var valor = item ? item.Cantidad : null;
    if (typeof valor === 'number') {
      a = valor;
    } else {
      var t = valor == null ? '' : String(valor).trim();
      if (t !== '') {
        var partes = t.split('/');
        a = convertirNumero(partes[0]);
        if (partes.length >= 2) { b = convertirNumero(partes[1]); }
      }
    }
    var t2 = item && item.Cantidad2 != null ? String(item.Cantidad2).trim() : '';
    if (t2 !== '') {
      var v2 = convertirNumero(t2);
      if (b == null) { b = v2; }
    }
    return { A: a, B: b };
  }

  function testCantidadItemIgual(itemExcel, itemOdoo) {
    var a = getCantidadItem(itemExcel);
    var b = getCantidadItem(itemOdoo);
    // Cantidades compuestas: "19,53/279" y "279/19,530" son la misma
    // cantidad con las partes en otro orden (Kg/Un vs Un/Kg). Se
    // comparan como multiconjunto, sin importar el orden.
    var pa = [];
    var pb = [];
    if (a.A != null) { pa.push(a.A); }
    if (a.B != null) { pa.push(a.B); }
    if (b.A != null) { pb.push(b.A); }
    if (b.B != null) { pb.push(b.B); }
    if (pa.length !== pb.length) { return false; }
    if (pa.length === 0) { return true; }
    var usados = {};
    for (var i = 0; i < pa.length; i++) {
      var hallado = false;
      for (var j = 0; j < pb.length; j++) {
        if (usados[j]) { continue; }
        if (testNumeroIgual(pa[i], pb[j])) {
          usados[j] = true;
          hallado = true;
          break;
        }
      }
      if (!hallado) { return false; }
    }
    return true;
  }

  function unidadNorm(unidad) {
    if (unidad == null || String(unidad).trim() === '') { return ''; }
    var u = removeDiacritics(String(unidad)).toUpperCase().trim();
    if (u === '.' || u === '-') { return ''; }
    u = u.replace(/\s/g, '');
    var salida = [];
    u.split('/').forEach(function (p) {
      var p2 = p.replace(/\.+$/, '');
      if (/^UN(IDADE)?S?$/.test(p2) || p2 === 'UNID') { salida.push('UN'); }
      else if (/^K(G|ILOS?|GR?S?)$/.test(p2)) { salida.push('KG'); }
      else if (/^(L|LT|LTS|LITROS?|LITRO)$/.test(p2)) { salida.push('L'); }
      else if (/^(GR|GRS|GRAMOS?)$/.test(p2)) { salida.push('GR'); }
      else if (p2 === '') { /* nada */ }
      else { salida.push(p2); }
    });
    salida.sort();
    return salida.join('/');
  }

  function unidadTexto(item) {
    var u1 = item && item.Unidad != null ? String(item.Unidad) : '';
    var u2 = item && item.Unidad2 != null ? String(item.Unidad2) : '';
    if (u2.trim() !== '') { return u1 + '/' + u2; }
    return u1;
  }

  function nombreClave(nombre) {
    return textoNorm(nombre);
  }

  function nombreSinParentesis(nombre) {
    var n = nombreClave(nombre).replace(/\(.*?\)/g, ' ');
    return n.replace(/\s+/g, ' ').trim();
  }

  function similitudProducto(a, b) {
    var pa = palabras(a);
    var pb = palabras(b);
    if (!pa.length || !pb.length) { return 0; }
    var sa = {}, sb = {};
    pa.forEach(function (x) { sa[x] = 1; });
    pb.forEach(function (x) { sb[x] = 1; });
    var inter = 0, fuerte = false;
    Object.keys(sa).forEach(function (x) {
      if (sb[x]) {
        inter++;
        if (x.length >= 4 && !/^\d+$/.test(x)) { fuerte = true; }
      }
    });
    if (inter === 0 || !fuerte) { return 0; }
    return inter / Math.min(Object.keys(sa).length, Object.keys(sb).length);
  }

  // Clave estable para emparejar productos cortos (Ajo) y singular/plural
  // (Huevo / Huevos), que la similitud normal no reconoce.
  function claveEmparejeProducto(t) {
    var out = [];
    palabras(t).forEach(function (p) {
      var q = p;
      if (q.length > 3 && q.charAt(q.length - 1) === 'S') { q = q.slice(0, -1); }
      if (q !== '') { out.push(q); }
    });
    return out.join(' ');
  }

  function claveOrden(t) {
    var s = removeDiacritics(t == null ? '' : t).toUpperCase().trim();
    return s.replace(/\d+/g, function (m) {
      while (m.length < 8) { m = '0' + m; }
      return m;
    });
  }

  // ==========================================================
  //  Bytes, inflate y ZIP
  // ==========================================================

  function latin1(bytes) {
    var s = '';
    var CH = 8192;
    for (var i = 0; i < bytes.length; i += CH) {
      s += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(i + CH, bytes.length)));
    }
    return s;
  }

  function aBytes(s) {
    var b = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) { b[i] = s.charCodeAt(i) & 0xff; }
    return b;
  }

  // Descomprime leyendo el stream a mano: Response(stream).arrayBuffer()
  // falla en algunos Chromium y ademas descarta datos si sobran bytes al final.
  async function descomprimirConReader(data, modo) {
    var ds = new DecompressionStream(modo);
    var reader = new Blob([data]).stream().pipeThrough(ds).getReader();
    var partes = [];
    var total = 0;
    var fallo = null;
    try {
      for (;;) {
        var r = await reader.read();
        if (r.done) { break; }
        if (r.value && r.value.length) {
          partes.push(r.value);
          total += r.value.length;
        }
      }
    } catch (e) {
      fallo = e;
    }
    if (total === 0) {
      if (fallo) { throw fallo; }
      return new Uint8Array(0);
    }
    var out = new Uint8Array(total);
    var off = 0;
    for (var i = 0; i < partes.length; i++) {
      out.set(partes[i], off);
      off += partes[i].length;
    }
    return out;
  }

  async function inflar(data, modo) {
    var intentos;
    if (modo === 'zlib') {
      intentos = [['deflate', data]];
    } else if (modo === 'raw') {
      intentos = [['deflate-raw', data]];
    } else {
      intentos = [['deflate-raw', data], ['deflate-raw', data.subarray(2)], ['deflate', data]];
    }
    for (var i = 0; i < intentos.length; i++) {
      try {
        return await descomprimirConReader(intentos[i][1], intentos[i][0]);
      } catch (e) { /* siguiente intento */ }
    }
    return null;
  }

  function u16(dv, o) { return dv.getUint16(o, true); }
  function u32(dv, o) { return dv.getUint32(o, true); }

  async function leerZip(buffer) {
    var u8 = new Uint8Array(buffer);
    var dv = new DataView(buffer);
    var eocd = -1;
    var desde = Math.max(0, u8.length - 66000);
    for (var i = u8.length - 22; i >= desde; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) { throw new Error('El archivo no es un ZIP/XLSX valido.'); }

    var cantidad = u16(dv, eocd + 10);
    var off = u32(dv, eocd + 16);
    var entradas = {};
    var dec = new TextDecoder('utf-8');

    for (var n = 0; n < cantidad; n++) {
      if (u32(dv, off) !== 0x02014b50) { break; }
      var metodo = u16(dv, off + 10);
      var csize = u32(dv, off + 20);
      var nameLen = u16(dv, off + 28);
      var extraLen = u16(dv, off + 30);
      var commLen = u16(dv, off + 32);
      var localOff = u32(dv, off + 42);
      var nombre = dec.decode(u8.subarray(off + 46, off + 46 + nameLen));
      entradas[nombre] = { metodo: metodo, csize: csize, localOff: localOff };
      off += 46 + nameLen + extraLen + commLen;
    }

    return {
      tiene: function (nombre) { return !!entradas[nombre]; },
      bytes: async function (nombre) {
        var e = entradas[nombre];
        if (!e) { return null; }
        var lo = e.localOff;
        if (u32(dv, lo) !== 0x04034b50) { throw new Error('ZIP danado en ' + nombre); }
        var nl = u16(dv, lo + 26);
        var xl = u16(dv, lo + 28);
        var ini = lo + 30 + nl + xl;
        var crudo = u8.subarray(ini, ini + e.csize);
        if (e.metodo === 0) { return crudo; }
        if (e.metodo === 8) {
          var inf = await inflar(crudo, 'raw');
          if (!inf) { throw new Error('No se pudo descomprimir ' + nombre); }
          return inf;
        }
        throw new Error('Metodo de compresion no soportado en ' + nombre);
      },
      texto: async function (nombre) {
        var b = await this.bytes(nombre);
        return b == null ? null : new TextDecoder('utf-8').decode(b);
      }
    };
  }

  // ==========================================================
  //  XML de Excel
  // ==========================================================

  function decodificarEntidades(s) {
    return s
      .replace(/&#x([0-9A-Fa-f]+);/g, function (m, h) { return String.fromCodePoint(parseInt(h, 16)); })
      .replace(/&#(\d+);/g, function (m, d) { return String.fromCodePoint(parseInt(d, 10)); })
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');
  }

  function sinTags(s) {
    return decodificarEntidades(String(s).replace(/<[^>]*>/g, ''));
  }

  function parseSharedStrings(xml) {
    var out = [];
    if (!xml) { return out; }
    var rx = /<si>([\s\S]*?)<\/si>/g;
    var m;
    while ((m = rx.exec(xml)) !== null) { out.push(sinTags(m[1])); }
    return out;
  }

  function atributo(attrs, nombre) {
    var m = new RegExp('\\b' + nombre + '\\s*=\\s*"([^"]*)"').exec(attrs);
    return m ? m[1] : null;
  }

  // Devuelve { celdas: {ref:{v,f,t}}, maxFila, maxCol }
  function parseHoja(xml, shared) {
    var celdas = {};
    var maxFila = 0, maxCol = 0;
    if (!xml) { return { celdas: celdas, maxFila: 0, maxCol: 0 }; }

    var rx = /<c\s+([^>]*?)(\/?)>/g;
    var m;
    while ((m = rx.exec(xml)) !== null) {
      var attrs = m[1];
      var autocierre = m[2] === '/';
      var ref = atributo(attrs, 'r');
      var inner = '';
      if (!autocierre) {
        var fin = xml.indexOf('</c>', rx.lastIndex);
        if (fin < 0) { break; }
        inner = xml.slice(rx.lastIndex, fin);
        rx.lastIndex = fin + 4;
      }
      if (!ref) { continue; }

      var tipo = atributo(attrs, 't');
      var mv = /<v>([\s\S]*?)<\/v>/.exec(inner);
      var mf = /<f[^>]*>([\s\S]*?)<\/f>/.exec(inner);
      var mi = /<is>([\s\S]*?)<\/is>/.exec(inner);
      var valor = null;

      if (mv) {
        var crudo = decodificarEntidades(mv[1]);
        if (tipo === 's') {
          var idx = parseInt(crudo, 10);
          valor = shared[idx] != null ? shared[idx] : '';
        } else if (tipo === 'str') {
          valor = crudo;
        } else if (tipo === 'b') {
          valor = crudo === '1';
        } else if (tipo === 'e') {
          valor = crudo;
        } else {
          var num = parseFloat(crudo);
          valor = isNaN(num) ? crudo : num;
        }
      } else if (mi) {
        valor = sinTags(mi[1]);
      }

      celdas[ref] = { v: valor, f: mf ? decodificarEntidades(mf[1]) : null, t: tipo };

      var mr = /^([A-Z]+)(\d+)$/.exec(ref);
      if (mr) {
        var fila = parseInt(mr[2], 10);
        var col = letraACol(mr[1]);
        if (fila > maxFila) { maxFila = fila; }
        if (col > maxCol) { maxCol = col; }
      }
    }
    return { celdas: celdas, maxFila: maxFila, maxCol: maxCol };
  }

  function letraACol(letras) {
    var n = 0;
    for (var i = 0; i < letras.length; i++) { n = n * 26 + (letras.charCodeAt(i) - 64); }
    return n;
  }

  function colALetra(n) {
    var s = '';
    while (n > 0) {
      var r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  // ==========================================================
  //  Evaluador de formulas (IMPRESION)
  // ==========================================================

  function textoExcel(v) {
    if (v == null) { return ''; }
    if (typeof v === 'number') { return formatNumero(v); }
    if (typeof v === 'boolean') { return v ? 'VERDADERO' : 'FALSO'; }
    return String(v);
  }

  function aNumero(v) {
    if (v == null || v === '') { return 0; }
    if (typeof v === 'number') { return v; }
    if (typeof v === 'boolean') { return v ? 1 : 0; }
    var n = convertirNumero(v);
    return n == null ? 0 : n;
  }

  function compararExcel(op, a, b) {
    if (op === '=') { return igualExcel(a, b); }
    if (op === '<>') { return !igualExcel(a, b); }
    var na = typeof a === 'number', nb = typeof b === 'number';
    if (na && nb) {
      if (op === '<') { return a < b; }
      if (op === '>') { return a > b; }
      if (op === '<=') { return a <= b; }
      if (op === '>=') { return a >= b; }
    }
    var sa = String(a == null ? '' : a).toLowerCase();
    var sb = String(b == null ? '' : b).toLowerCase();
    if (op === '<') { return sa < sb; }
    if (op === '>') { return sa > sb; }
    if (op === '<=') { return sa <= sb; }
    if (op === '>=') { return sa >= sb; }
    return false;
  }

  function igualExcel(a, b) {
    var na = convertirNumero(a), nb = convertirNumero(b);
    if (na != null && nb != null) { return na === nb; }
    return String(a == null ? '' : a).toLowerCase() === String(b == null ? '' : b).toLowerCase();
  }

  function verdadero(v) {
    if (v == null) { return false; }
    if (typeof v === 'boolean') { return v; }
    if (typeof v === 'number') { return v !== 0; }
    return String(v).toUpperCase() === 'VERDADERO' || String(v).toUpperCase() === 'TRUE';
  }

  // Normaliza prefijos de hoja: deja solo "Base!" o nada.
  // Importante: los nombres de hoja pueden tener acentos en minuscula
  // ("Impresión!"); si no se incluyen, el recorte deja "Impresió$F$41"
  // y la formula se evalua mal.
  function normalizarFormula(f) {
    return String(f).replace(/([A-Za-zÁÉÍÓÚÑÜáéíóúñü_][A-Za-z0-9ÁÉÍÓÚÑÜáéíóúñü_ .]*)!/g, function (m, nombre) {
      return /^\s*base\s*$/i.test(nombre) ? 'Base!' : '';
    });
  }

  var RX_TOKEN = new RegExp(
    '"(?:[^"]|"")*"' +
    '|Base!\\$?[A-Z]{1,3}\\$?\\d+(?::\\$?[A-Z]{1,3}\\$?\\d+)?' +
    '|Base!\\$?[A-Z]{1,3}:\\$?[A-Z]{1,3}' +
    '|\\$?[A-Z]{1,3}\\$?\\d+(?::\\$?[A-Z]{1,3}\\$?\\d+)?' +
    '|\\$?[A-Z]{1,3}:\\$?[A-Z]{1,3}' +
    '|[A-Za-z][A-Za-z0-9._]*' +
    '|\\d+(?:\\.\\d+)?(?:[eE][-+]?\\d+)?' +
    '|[+\\-*\\/&<>=(),]', 'g');

  function tokenizar(f) {
    var out = [];
    var m;
    RX_TOKEN.lastIndex = 0;
    while ((m = RX_TOKEN.exec(f)) !== null) { out.push(m[0]); }
    return out;
  }

  // ctx: { base, imp, n11 }
  function evaluarFormula(formula, ctx) {
    var toks = tokenizar(normalizarFormula(formula));
    var pos = 0;
    function peek() { return pos < toks.length ? toks[pos] : null; }
    function next() { return toks[pos++]; }

    function rangoBase(tok) {
      var m = /^Base!\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/.exec(tok);
      if (m) { return { rango: true, c1: letraACol(m[1]), c2: letraACol(m[2]) }; }
      return null;
    }

    function valorBase(tok) {
      var m = /^Base!\$?([A-Z]{1,3})\$?(\d+)$/.exec(tok);
      if (!m) { return null; }
      return ctx.baseValor(m[1], parseInt(m[2], 10));
    }

    function llamar(nombre, args) {
      if (nombre === 'IF') {
        return verdadero(args[0]) ? (args.length > 1 ? args[1] : true) : (args.length > 2 ? args[2] : false);
      }
      if (nombre === 'ROUNDUP') {
        var x = aNumero(args[0]);
        var d = args.length > 1 ? Math.trunc(aNumero(args[1])) : 0;
        var p = Math.pow(10, d);
        var v = Math.round(x * p * 1e9) / 1e9;
        return (v < 0 ? -Math.ceil(-v - 1e-9) : Math.ceil(v - 1e-9)) / p;
      }
      if (nombre === 'ROUND' || nombre === 'ROUNDDOWN' || nombre === 'INT') {
        var y = aNumero(args[0]);
        var dd = args.length > 1 ? Math.trunc(aNumero(args[1])) : 0;
        var pp = Math.pow(10, dd);
        if (nombre === 'INT') { return Math.floor(y); }
        return (nombre === 'ROUND' ? Math.round(y * pp) : Math.floor(y * pp)) / pp;
      }
      if (nombre === 'CONCATENATE' || nombre === 'CONCAT') {
        return args.map(textoExcel).join('');
      }
      if (nombre === 'ABS') { return Math.abs(aNumero(args[0])); }
      if (nombre === 'MIN') { return Math.min.apply(null, args.map(aNumero)); }
      if (nombre === 'MAX') { return Math.max.apply(null, args.map(aNumero)); }
      if (nombre === 'AND') { return args.every(verdadero); }
      if (nombre === 'OR') { return args.some(verdadero); }
      if (nombre === 'IFERROR') {
        try { return args[0]; } catch (e) { return args.length > 1 ? args[1] : ''; }
      }
      if (nombre === 'VLOOKUP') {
        var clave = args[0];
        var rango = args[1];
        var col = Math.trunc(aNumero(args[2]));
        if (!rango || !rango.rango) { return null; }
        return ctx.buscar(clave, rango.c1, rango.c2, col);
      }
      if (nombre === 'LEN') { return textoExcel(args[0]).length; }
      if (nombre === 'TRIM') { return textoExcel(args[0]).trim(); }
      if (nombre === 'UPPER') { return textoExcel(args[0]).toUpperCase(); }
      if (nombre === 'LOWER') { return textoExcel(args[0]).toLowerCase(); }
      if (nombre === 'VALUE') { var nv = convertirNumero(args[0]); return nv == null ? 0 : nv; }
      return '';
    }

    function primario() {
      var t = next();
      if (t == null) { return ''; }
      if (t === '(') {
        var v = expr();
        if (peek() === ')') { next(); }
        return v;
      }
      if (t.charAt(0) === '"') {
        return t.slice(1, -1).replace(/""/g, '"');
      }
      var rb = rangoBase(t);
      if (rb) { return rb; }
      if (/^Base!/.test(t)) { return valorBase(t); }
      if (/^\$?[A-Z]{1,3}\$?\d+$/.test(t)) {
        var vv = ctx.valorImp(t);
        return vv == null ? 0 : vv;
      }
      if (/^\$?[A-Z]{1,3}:\$?[A-Z]{1,3}$/.test(t)) {
        var mm = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/.exec(t);
        return { rango: true, c1: letraACol(mm[1]), c2: letraACol(mm[2]) };
      }
      if (/^[A-Za-z]/.test(t)) {
        if (peek() === '(') {
          next();
          var args = [];
          if (peek() !== ')') {
            args.push(expr());
            while (peek() === ',') { next(); args.push(expr()); }
          }
          if (peek() === ')') { next(); }
          return llamar(t.toUpperCase(), args);
        }
        return '';
      }
      if (/^\d/.test(t)) { return parseFloat(t); }
      return '';
    }

    function unario() {
      // En Excel el "+" unario es no-op (no convierte texto a numero):
      // +VLOOKUP(...) devuelve "DMC" tal cual.
      if (peek() === '+') { next(); return unario(); }
      if (peek() === '-') { next(); return -aNumero(unario()); }
      return primario();
    }

    function mul() {
      var a = unario();
      while (peek() === '*' || peek() === '/') {
        var op = next();
        var b = unario();
        a = op === '*' ? aNumero(a) * aNumero(b) : aNumero(a) / aNumero(b);
      }
      return a;
    }

    function suma() {
      var a = mul();
      while (peek() === '+' || peek() === '-') {
        var op = next();
        var b = mul();
        a = op === '+' ? aNumero(a) + aNumero(b) : aNumero(a) - aNumero(b);
      }
      return a;
    }

    function concat() {
      var a = suma();
      while (peek() === '&') {
        next();
        a = textoExcel(a) + textoExcel(suma());
      }
      return a;
    }

    function comparacion() {
      var a = concat();
      while (peek() && /^(=|<>|<=|>=|<|>)$/.test(peek())) {
        var op = next();
        a = compararExcel(op, a, concat());
      }
      return a;
    }

    function expr() { return comparacion(); }

    return expr();
  }

  // ==========================================================
  //  Libro de Excel: Base + IMPRESION
  // ==========================================================

  async function abrirLibro(buffer) {
    var zip = await leerZip(buffer);

    var wb = await zip.texto('xl/workbook.xml');
    var rels = await zip.texto('xl/_rels/workbook.xml.rels');
    if (!wb || !rels) { throw new Error('El Excel no tiene estructura de libro valida.'); }

    var mapaRels = {};
    var rxRel = /<Relationship\b([^>]*)\/?>/g;
    var mr;
    while ((mr = rxRel.exec(rels)) !== null) {
      var id = atributo(mr[1], 'Id');
      var target = atributo(mr[1], 'Target');
      if (id && target) {
        target = target.replace(/^\/?xl\//, '').replace(/^\.\//, '');
        mapaRels[id] = target;
      }
    }

    var hojas = {};
    var rxHoja = /<sheet\b([^>]*)\/?>/g;
    while ((mr = rxHoja.exec(wb)) !== null) {
      var nombre = atributo(mr[1], 'name');
      var rid = atributo(mr[1], 'r:id');
      if (nombre && rid && mapaRels[rid]) { hojas[nombre] = 'xl/' + mapaRels[rid]; }
    }

    var nombreBase = null, nombreImp = null;
    Object.keys(hojas).forEach(function (n) {
      if (!nombreBase && n === 'Base') { nombreBase = n; }
      if (!nombreImp && /^IMPRESI/i.test(n)) { nombreImp = n; }
    });
    if (!nombreBase) { throw new Error("El Excel no tiene una hoja llamada 'Base'."); }
    if (!nombreImp) { throw new Error("El Excel no tiene una hoja llamada 'IMPRESION'."); }

    var shared = parseSharedStrings(await zip.texto('xl/sharedStrings.xml'));
    var hojaBase = parseHoja(await zip.texto(hojas[nombreBase]), shared);
    var hojaImp = parseHoja(await zip.texto(hojas[nombreImp]), shared);

    return {
      base: hojaBase,
      imp: hojaImp,
      nombreBase: nombreBase,
      nombreImp: nombreImp
    };
  }

  function valorDe(celda) {
    if (!celda) { return null; }
    return celda.v == null ? null : celda.v;
  }

  function baseValorDe(base, letra, fila) {
    var celda = base.celdas[letra + fila];
    return valorDe(celda);
  }

  // Al evaluar una formula, una celda vacia vale 0 (asi lo hace Excel):
  // p.ej. B17 = Base!$C$20 con C20 vacia devuelve 0, y la fila Azucar
  // se conserva con unidad "".
  function baseValorFormula(base, letra, fila) {
    var v = baseValorDe(base, letra, fila);
    return v == null ? 0 : v;
  }

  // VLOOKUP exacto sobre columnas de Base (incluye fila 1: encabezado).
  function buscarEnBase(base, clave, colDesde, colHasta, indice) {
    var filaObjetivo = null;
    var letraClave = colALetra(colDesde);
    for (var r = 1; r <= base.maxFila; r++) {
      var v = baseValorDe(base, letraClave, r);
      if (v == null || v === '') { continue; }
      if (igualExcel(v, clave)) { filaObjetivo = r; break; }
    }
    if (filaObjetivo == null) { return null; }
    var letraDestino = colALetra(colDesde + indice - 1);
    if (colDesde + indice - 1 > colHasta) { return null; }
    return baseValorDe(base, letraDestino, filaObjetivo);
  }

  // Detecta el formato de la hoja de impresion:
  //   viejo (Brown): N11 = codigo, B10 = escuela, B11 = direccion,
  //                  F25 = DMC, F46 = cupos, fecha G7/H7/I7.
  //   nuevo (Lomas): N12 = codigo, B11 = escuela, B12 = direccion,
  //                  F26 = DMC, F41 = cupos, fecha G5/H5/I5.
  // La celda del codigo se busca por la etiqueta "Codigo para impresion",
  // asi no depende de una fila/columna fija.
  function detectarLayoutImp(libro) {
    var imp = libro.imp || { celdas: {} };
    var refCodigo = '';

    for (var r = 1; r <= 20 && !refCodigo; r++) {
      for (var c = 1; c <= 20; c++) {
        var celda = imp.celdas[colALetra(c) + r];
        if (!celda || celda.v == null) { continue; }
        var txt = removeDiacritics(String(celda.v)).toUpperCase().replace(/\s+/g, ' ').trim();
        if (/^CODIGO PARA IMPRESI/.test(txt)) {
          refCodigo = colALetra(c + 1) + r;
          break;
        }
      }
    }

    if (!refCodigo) {
      var n11 = imp.celdas['N11'];
      var n12 = imp.celdas['N12'];
      if (n11 && n11.v != null && !n11.f) { refCodigo = 'N11'; }
      else if (n12 && n12.v != null && !n12.f) { refCodigo = 'N12'; }
      else { refCodigo = 'N11'; }
    }

    var nuevo = /^N12$/i.test(refCodigo);
    return {
      codigoRef: refCodigo,
      nuevo: nuevo,
      escuelaRef: nuevo ? 'B11' : 'B10',
      direccionRef: nuevo ? 'B12' : 'B11',
      localidadRef: nuevo ? 'F12' : 'F11',
      tipoRef: nuevo ? 'N13' : 'N12',
      dmcRef: nuevo ? 'F26' : 'F25',
      cuposRef: nuevo ? 'F41' : 'F46',
      fechaRefs: nuevo ? ['G5', 'H5', 'I5'] : ['G7', 'H7', 'I7'],
      fechaRef: nuevo ? '' : 'V7',
      g1: nuevo ? [17, 22] : [15, 21],
      g2: nuevo ? [29, 36] : [30, 38]
    };
  }

  function crearContexto(libro, codigo, layout) {
    layout = layout || detectarLayoutImp(libro);
    var memo = {};
    var enCurso = {};
    var ctx = {
      base: libro.base,
      n11: codigo,
      layout: layout,
      baseValor: function (letra, fila) { return baseValorFormula(libro.base, letra, fila); },
      buscar: function (clave, c1, c2, indice) { return buscarEnBase(libro.base, clave, c1, c2, indice); },
      valorImp: function (ref) {
        ref = ref.replace(/\$/g, '').toUpperCase();
        if (ref === layout.codigoRef) { return codigo; }
        if (Object.prototype.hasOwnProperty.call(memo, ref)) { return memo[ref]; }
        if (enCurso[ref]) { return null; }
        var celda = libro.imp.celdas[ref];
        if (!celda) { return null; }
        if (celda.f) {
          enCurso[ref] = 1;
          var v = evaluarFormula(celda.f, ctx);
          delete enCurso[ref];
          memo[ref] = v;
          return v;
        }
        memo[ref] = celda.v;
        return celda.v;
      }
    };
    return ctx;
  }

  // Port de Get-ImpresionDatos.
  function impresionDatos(libro, codigo) {
    var layout = detectarLayoutImp(libro);
    var ctx = crearContexto(libro, codigo, layout);

    function texto(ref) {
      var v = ctx.valorImp(ref);
      return v == null ? '' : String(v).trim();
    }
    function numero(ref) {
      return convertirNumero(ctx.valorImp(ref));
    }

    var res = {
      Codigo: codigo,
      Escuela: texto(layout.escuelaRef),
      Direccion: texto(layout.direccionRef),
      Localidad: texto(layout.localidadRef),
      Fecha: layout.fechaRef ? texto(layout.fechaRef) : '',
      FechaCanonica: '',
      Tipo: texto(layout.tipoRef),
      Dmc: ctx.valorImp(layout.dmcRef),
      Cupos: ctx.valorImp(layout.cuposRef),
      Layout: layout.nuevo ? 'nuevo' : 'viejo',
      G1: [],
      G2: []
    };

    // La fecha del remito se arma con tres celdas (dia, mes, anio).
    // En el formato viejo quedan en G7/H7/I7; en el nuevo, en G5/H5/I5.
    var fDia = convertirNumero(ctx.valorImp(layout.fechaRefs[0]));
    var fMes = convertirNumero(ctx.valorImp(layout.fechaRefs[1]));
    var fAnio = convertirNumero(ctx.valorImp(layout.fechaRefs[2]));
    if (fDia != null && fMes != null && fAnio != null &&
      fMes >= 1 && fMes <= 12 && fDia >= 1 && fDia <= 31) {
      var p2 = function (n) { return (n < 10 ? '0' : '') + n; };
      res.FechaCanonica = Math.trunc(fAnio) + '-' + p2(Math.trunc(fMes)) + '-' + p2(Math.trunc(fDia));
    }
    if (res.FechaCanonica === '') { res.FechaCanonica = fechaCanonica(res.Fecha, 'mdy'); }

    [{ filas: layout.g1, destino: res.G1 }, { filas: layout.g2, destino: res.G2 }].forEach(function (bloque) {
      var desde = bloque.filas[0], hasta = bloque.filas[1];
      for (var r = desde; r <= hasta; r++) {
        var cant = ctx.valorImp('A' + r);
        var uni = texto('B' + r);
        var desc = texto('C' + r);

        if (desc === '' || desc === '0') { continue; }
        // Celdas con formulas que devuelven FALSE / errores no son
        // productos (p.ej. filas vacias de la hoja nueva).
        if (/^(FALSE|VERDADERO|TRUE|#N\/A|#VALOR!|#VALUE!|#REF!|#DIV\/0!)$/i.test(desc)) { continue; }
        // Filas de titulo ("CUPOS", "CUPOS PATOLOGIA", etc.), no productos.
        if (/^CUPOS\b/i.test(desc) || /^CUPOS\b/i.test(uni)) { continue; }

        // Filas de ingredientes (unidad "." o "-"): se agregan a la
        // descripcion del producto anterior para mostrar la descripcion
        // completa (ej. "Tarta ... compuesta por:").
        if (uni === '.' || uni === '-') {
          var prev = bloque.destino[bloque.destino.length - 1];
          if (prev) {
            prev.Producto = (prev.Producto + ' - ' + desc).trim();
          }
          continue;
        }
        if (uni === '') { continue; }
        if (uni === '0') { uni = ''; }

        var cantNum = convertirNumero(cant);
        if (cantNum != null && cantNum === 0) { cant = ''; }

        bloque.destino.push({
          Cantidad: cant == null ? '' : cant,
          Cantidad2: '',
          Unidad: uni,
          Unidad2: '',
          Producto: desc
        });
      }
    });

    return res;
  }

  // Port de Get-BaseRows.
  // `fuente` identifica el archivo Excel del que sale cada fila (0, 1, ...)
  // para poder leer la hoja IMPRESION del libro correcto cuando se cargan
  // varios Excel a la vez. `Clave` es unica entre todos los archivos.
  function filasBase(libro, fuente) {
    fuente = (fuente == null) ? 0 : Number(fuente);
    var base = libro.base;
    var encabezados = {};
    for (var c = 1; c <= 40; c++) {
      var txt = valorDe(base.celdas[colALetra(c) + '1']);
      txt = txt == null ? '' : String(txt).trim();
      if (txt !== '') {
        var clave = textoNorm(txt);
        if (!Object.prototype.hasOwnProperty.call(encabezados, clave)) { encabezados[clave] = c; }
        else { encabezados[clave + '#2'] = c; }
      }
    }

    function buscarCol(nombres, porDefecto) {
      for (var i = 0; i < nombres.length; i++) {
        var k = textoNorm(nombres[i]);
        if (Object.prototype.hasOwnProperty.call(encabezados, k)) { return encabezados[k]; }
      }
      return porDefecto;
    }

    var colCodigo = buscarCol(['N', 'N°', 'CODIGO', 'COD'], 15);
    var colEscuela = buscarCol(['ESCUELA'], 16);
    var colDmc = buscarCol(['CUPOS DMC TOTALES', 'DMC TOTALES'], 28);
    var colComedor = buscarCol(['CUPOS COMEDOR TOTALES'], 29);
    var colVianda = buscarCol(['CUPOS VIANDAS TOTALES', 'CUPOS VIANDA TOTALES'], 30);
    var colListo = 31;
    if (Object.prototype.hasOwnProperty.call(encabezados, 'CUPOS LISTO CONSUMO#2')) { colListo = encabezados['CUPOS LISTO CONSUMO#2']; }
    else if (Object.prototype.hasOwnProperty.call(encabezados, 'CUPOS LISTO CONSUMO')) { colListo = encabezados['CUPOS LISTO CONSUMO']; }
    var colSam = buscarCol(['CUPOS SAM LANUS TOTALES', 'CUPOS SAM LANUS', 'SAM LANUS TOTALES', 'CUPOS SAM LANUS (BASE)'], 0);
    var colModalidad = buscarCol(['MODALIDAD'], 32);
    var colObservacion = buscarCol(['OBSERVACION'], 33);

    var filas = [];
    for (var r = 2; r <= base.maxFila; r++) {
      var escuela = valorDe(base.celdas[colALetra(colEscuela) + r]);
      escuela = escuela == null ? '' : String(escuela).trim();
      if (escuela === '') { continue; }

      var codigoVal = valorDe(base.celdas[colALetra(colCodigo) + r]);
      var codigo = convertirNumero(codigoVal);
      if (codigo == null) { continue; }

      var modalidad = valorDe(base.celdas[colALetra(colModalidad) + r]);
      var observacion = valorDe(base.celdas[colALetra(colObservacion) + r]);

      filas.push({
        Fila: r,
        Fuente: fuente,
        Clave: fuente + '#' + Math.trunc(codigo),
        Codigo: Math.trunc(codigo),
        Escuela: escuela,
        Modalidad: modalidad == null ? '' : String(modalidad).trim(),
        Dmc: valorDe(base.celdas[colALetra(colDmc) + r]),
        Comedor: valorDe(base.celdas[colALetra(colComedor) + r]),
        Vianda: valorDe(base.celdas[colALetra(colVianda) + r]),
        Listo: valorDe(base.celdas[colALetra(colListo) + r]),
        Sam: colSam > 0 ? valorDe(base.celdas[colALetra(colSam) + r]) : null,
        Observacion: observacion == null ? '' : String(observacion).trim()
      });
    }
    return filas;
  }

  // ==========================================================
  //  PDF: objetos, streams y texto
  // ==========================================================

  function unescapePdf(raw) {
    var sb = '';
    var i = 0;
    while (i < raw.length) {
      var ch = raw.charAt(i);
      if (ch !== '\\') { sb += ch; i++; continue; }
      i++;
      if (i >= raw.length) { break; }
      var n = raw.charAt(i);
      if (n === 'n') { sb += '\n'; i++; }
      else if (n === 'r') { sb += '\r'; i++; }
      else if (n === 't') { sb += '\t'; i++; }
      else if (n === 'b') { sb += String.fromCharCode(8); i++; }
      else if (n === 'f') { sb += String.fromCharCode(12); i++; }
      else if (n === '(' || n === ')' || n === '\\') { sb += n; i++; }
      else if (n >= '0' && n <= '7') {
        var oct = '';
        var j = 0;
        while (j < 3 && i < raw.length && raw.charAt(i) >= '0' && raw.charAt(i) <= '7') {
          oct += raw.charAt(i); i++; j++;
        }
        sb += String.fromCharCode(parseInt(oct, 8));
      } else { sb += n; i++; }
    }
    return sb;
  }

  async function abrirPdf(buffer) {
    var bytes = new Uint8Array(buffer);
    var s = latin1(bytes);
    var objs = {};
    var streams = {};
    var rxObj = /^(\d+)\s+0\s+obj\b/gm;
    var m;
    var spans = {};
    while ((m = rxObj.exec(s)) !== null) {
      var num = parseInt(m[1], 10);
      var start = m.index + m[0].length;
      var endObj = s.indexOf('endobj', start);
      if (endObj < 0) { continue; }
      var chunk = s.slice(start, endObj);
      objs[num] = chunk;
      var sIdx = chunk.indexOf('stream');
      if (sIdx >= 0) {
        var dStart = start + sIdx + 6;
        if (s.charAt(dStart) === '\r') { dStart++; }
        if (s.charAt(dStart) === '\n') { dStart++; }
        var dEnd = s.indexOf('endstream', dStart);
        if (dEnd > dStart) { spans[num] = { inicio: dStart, fin: dEnd }; }
      }
    }

    // El PDF define el largo exacto del stream en /Length. Usarlo evita
    // incluir el salto de linea previo a "endstream", que hace fallar al
    // descompresor del navegador ("junk after end of compressed data").
    Object.keys(spans).forEach(function (k) {
      var sp = spans[k];
      var dict = objs[k] || '';
      var largo = null;
      var mL = /\/Length\s+(\d+)(\s+0\s+R)?/.exec(dict);
      if (mL) {
        largo = parseInt(mL[1], 10);
        if (mL[2]) {
          var destino = objs[largo];
          var mNum = destino ? /^\s*(\d+)/.exec(destino) : null;
          largo = mNum ? parseInt(mNum[1], 10) : null;
        }
      }
      var fin = sp.fin;
      if (largo != null && largo > 0 && sp.inicio + largo <= sp.fin) {
        fin = sp.inicio + largo;
      } else {
        while (fin > sp.inicio && (s.charAt(fin - 1) === '\n' || s.charAt(fin - 1) === '\r')) { fin--; }
      }
      streams[k] = s.slice(sp.inicio, fin);
    });

    function dictBody(num) {
      var o = objs[num];
      if (o == null) { return ''; }
      var idx = o.indexOf('stream');
      return idx >= 0 ? o.slice(0, idx) : o;
    }

    async function getStream(num) {
      if (!Object.prototype.hasOwnProperty.call(streams, num)) { return null; }
      var dict = objs[num] || '';
      if (/\/FlateDecode/.test(dict)) {
        var inf = await inflar(aBytes(streams[num]), 'auto');
        return inf ? latin1(inf) : null;
      }
      return streams[num];
    }

    // ---- expandir ObjStm (por si el PDF los usa) ----
    var claves = Object.keys(objs);
    for (var k = 0; k < claves.length; k++) {
      var on = parseInt(claves[k], 10);
      if (!/\/Type\s*\/ObjStm/.test(objs[on])) { continue; }
      var dictTxt = objs[on];
      var mN = /\/N\s+(\d+)/.exec(dictTxt);
      var mF = /\/First\s+(\d+)/.exec(dictTxt);
      if (!mN || !mF) { continue; }
      var N = parseInt(mN[1], 10);
      var First = parseInt(mF[1], 10);
      var inf2 = /\/FlateDecode/.test(dictTxt)
        ? await inflar(aBytes(streams[on]), 'auto')
        : aBytes(streams[on] || '');
      if (!inf2) { continue; }
      var txt = latin1(inf2);
      var header = txt.slice(0, Math.min(First, txt.length));
      var body = txt.slice(Math.min(First, txt.length));
      var nums = header.match(/\d+\s+\d+/g) || [];
      var offs = nums.map(function (x) {
        var p = x.split(/\s+/);
        return { Num: parseInt(p[0], 10), Off: parseInt(p[1], 10) };
      });
      for (var q = 0; q < offs.length; q++) {
        var st = offs[q].Off;
        var en = q < offs.length - 1 ? offs[q + 1].Off : body.length;
        if (st >= body.length) { continue; }
        if (en > body.length) { en = body.length; }
        if (!Object.prototype.hasOwnProperty.call(objs, offs[q].Num)) {
          objs[offs[q].Num] = body.slice(st, en);
        }
      }
    }

    // ---- ToUnicode ----
    var cmapCache = {};
    async function getToUnicode(fontNum) {
      if (Object.prototype.hasOwnProperty.call(cmapCache, fontNum)) { return cmapCache[fontNum]; }
      var map = {};
      var dict = dictBody(fontNum);
      var mf = /\/ToUnicode\s+(\d+)\s+0\s+R/.exec(dict);
      if (mf) {
        var cm = await getStream(parseInt(mf[1], 10));
        if (cm) {
          var blk, rx;
          rx = /beginbfchar([\s\S]*?)endbfchar/g;
          while ((blk = rx.exec(cm)) !== null) {
            var pairRx = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g;
            var par;
            while ((par = pairRx.exec(blk[1])) !== null) {
              var code = parseInt(par[1], 16);
              var hex = par[2];
              var sb = '';
              for (var i2 = 0; i2 + 4 <= hex.length; i2 += 4) {
                sb += String.fromCharCode(parseInt(hex.substr(i2, 4), 16));
              }
              map[code] = sb;
            }
          }
          rx = /beginbfrange([\s\S]*?)endbfrange/g;
          while ((blk = rx.exec(cm)) !== null) {
            var bodyTxt = blk[1];
            var triRx = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g;
            var tri;
            while ((tri = triRx.exec(bodyTxt)) !== null) {
              var a = parseInt(tri[1], 16);
              var b = parseInt(tri[2], 16);
              var c = parseInt(tri[3], 16);
              for (var x = a; x <= b && (x - a) < 65536; x++) {
                map[x] = String.fromCharCode(c + (x - a));
              }
            }
            var arrRx = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[([\s\S]*?)\]/g;
            var arr;
            while ((arr = arrRx.exec(bodyTxt)) !== null) {
              var a2 = parseInt(arr[1], 16);
              var items = arr[3].match(/<([0-9A-Fa-f]+)>/g) || [];
              for (var i3 = 0; i3 < items.length; i3++) {
                var hx = items[i3].replace(/[<>]/g, '');
                var sb2 = '';
                for (var j2 = 0; j2 + 4 <= hx.length; j2 += 4) {
                  sb2 += String.fromCharCode(parseInt(hx.substr(j2, 4), 16));
                }
                map[a2 + i3] = sb2;
              }
            }
          }
        }
      }
      cmapCache[fontNum] = map;
      return map;
    }

    function decodeBytes(b, fontName, fonts) {
      if (!Object.prototype.hasOwnProperty.call(fonts, fontName)) { return latin1(b); }
      var cmap = fonts[fontName].cmap;
      if (cmap && Object.keys(cmap).length > 0) {
        var out = '';
        for (var i = 0; i + 1 < b.length; i += 2) {
          var code = (b[i] << 8) | b[i + 1];
          out += cmap[code] != null ? cmap[code] : String.fromCharCode(code);
        }
        return out;
      }
      return latin1(b);
    }

    function decodeStr(sv, fontName, fonts) {
      if (sv.charAt(0) === '(') { sv = sv.slice(1, -1); }
      return decodeBytes(aBytes(unescapePdf(sv)), fontName, fonts);
    }

    function decodeHex(sv, fontName, fonts) {
      var h = sv.replace(/[<>\s]/g, '');
      if (h.length % 2 === 1) { h += '0'; }
      var b = new Uint8Array(h.length / 2);
      for (var i = 0; i < b.length; i++) { b[i] = parseInt(h.substr(i * 2, 2), 16); }
      return decodeBytes(b, fontName, fonts);
    }

    // ---- paginas en orden ----
    var pageObjs = [];
    function walkPages(num) {
      var dict = dictBody(num);
      if (/\/Type\s*\/Pages/.test(dict)) {
        var mk = /\/Kids\s*\[([\s\S]*?)\]/.exec(dict);
        if (mk) {
          var rr = mk[1].match(/(\d+)\s+0\s+R/g) || [];
          rr.forEach(function (x) { walkPages(parseInt(x, 10)); });
        }
      } else if (/\/Type\s*\/Page[^s]/.test(dict)) {
        pageObjs.push(num);
      }
    }
    var root = -1;
    var ks = Object.keys(objs);
    for (var ki = 0; ki < ks.length; ki++) {
      if (/\/Type\s*\/Catalog/.test(objs[ks[ki]])) { root = parseInt(ks[ki], 10); break; }
    }
    if (root >= 0) {
      var pagesRef = /\/Pages\s+(\d+)\s+0\s+R/.exec(dictBody(root));
      if (pagesRef) { walkPages(parseInt(pagesRef[1], 10)); }
    }
    if (!pageObjs.length) {
      ks.sort(function (a, b) { return parseInt(a, 10) - parseInt(b, 10); });
      ks.forEach(function (x) {
        if (/\/Type\s*\/Page[^s]/.test(dictBody(parseInt(x, 10)))) { pageObjs.push(parseInt(x, 10)); }
      });
    }

    // ---- tokens de un content stream ----
    var TOKEN_RX = /<[0-9A-Fa-f\s]*>|\((?:[^()\\]|\\.)*\)|\[|\]|[-+]?\d*\.?\d+|\/[^\s\/<>\[\](){}]+|[A-Za-z*"']+/g;

    async function extractPage(pageNum) {
      var dict = dictBody(pageNum);
      var runs = [];

      var fonts = {};
      var resNum = -1;
      var mr = /\/Resources\s+(\d+)\s+0\s+R/.exec(dict);
      if (mr) { resNum = parseInt(mr[1], 10); }
      var resDict = resNum >= 0 ? dictBody(resNum) : dict;
      var mf = /\/Font\s*<<([\s\S]*?)>>/.exec(resDict);
      if (mf) {
        var frRx = /\/([^\s\/]+)\s+(\d+)\s+0\s+R/g;
        var fr;
        while ((fr = frRx.exec(mf[1])) !== null) {
          var fnum = parseInt(fr[2], 10);
          fonts[fr[1]] = { num: fnum, cmap: await getToUnicode(fnum) };
        }
      }

      var contents = [];
      var mc = /\/Contents\s*\[([\s\S]*?)\]/.exec(dict);
      if (mc) {
        var cr = mc[1].match(/(\d+)\s+0\s+R/g) || [];
        cr.forEach(function (x) { contents.push(parseInt(x, 10)); });
      } else {
        var mc2 = /\/Contents\s+(\d+)\s+0\s+R/.exec(dict);
        if (mc2) { contents.push(parseInt(mc2[1], 10)); }
      }

      var content = '';
      for (var ci = 0; ci < contents.length; ci++) {
        var t = await getStream(contents[ci]);
        if (t) { content += t + '\n'; }
      }
      if (content === '') { return runs; }

      var fontName = '';
      var fontSize = 10;
      var x = 0, y = 0, tx = 0, ty = 0;
      var fill = [0, 0, 0];
      var renderMode = 0;
      var stack = [];
      var inArray = false;
      var arrayItems = null;

      var tokens = content.match(TOKEN_RX) || [];
      for (var ti = 0; ti < tokens.length; ti++) {
        var tok = tokens[ti];
        var c0 = tok.charAt(0);

        if (tok === '[') { inArray = true; arrayItems = []; continue; }
        if (tok === ']') {
          if (inArray && arrayItems) { stack.push('ARRAY:' + arrayItems.join('|')); }
          inArray = false; arrayItems = null; continue;
        }
        if (inArray) {
          if (c0 === '<' || c0 === '(' || /^[-+]?\d*\.?\d+$/.test(tok)) { arrayItems.push(tok); }
          continue;
        }
        if (/^[-+]?\d*\.?\d+$/.test(tok)) { stack.push(parseFloat(tok)); continue; }
        if (c0 === '/') { stack.push(tok); continue; }
        if (c0 === '<') { stack.push(tok); continue; }
        if (c0 === '(') { stack.push(tok); continue; }

        var op = tok;
        var n = stack.length;

        if (op === 'BT') { x = 0; y = 0; tx = 0; ty = 0; }
        else if (op === 'ET') { /* nada */ }
        else if (op === 'Tm') {
          if (n >= 6) { x = Number(stack[n - 2]); y = Number(stack[n - 1]); }
        } else if (op === 'Td' || op === 'TD') {
          if (n >= 2) {
            tx = Number(stack[n - 2]); ty = Number(stack[n - 1]);
            x += tx; y += ty;
          }
        } else if (op === 'T*') { y += ty; }
        else if (op === 'Tf') {
          if (n >= 2) {
            fontName = String(stack[n - 2]).replace(/^\//, '');
            fontSize = Number(stack[n - 1]);
          }
        } else if (op === 'g') {
          if (n >= 1) { var v = Number(stack[n - 1]); fill = [v, v, v]; }
        } else if (op === 'rg' || op === 'sc' || op === 'scn') {
          if (n >= 3) { fill = [Number(stack[n - 3]), Number(stack[n - 2]), Number(stack[n - 1])]; }
          else if (n >= 1) { var v2 = Number(stack[n - 1]); fill = [v2, v2, v2]; }
        } else if (op === 'k') {
          if (n >= 4) {
            var c1 = Number(stack[n - 4]), m1 = Number(stack[n - 3]);
            var y1 = Number(stack[n - 2]), b1 = Number(stack[n - 1]);
            fill = [(1 - c1) * (1 - b1), (1 - m1) * (1 - b1), (1 - y1) * (1 - b1)];
          }
        } else if (op === 'Tr') {
          if (n >= 1) { renderMode = Math.trunc(Number(stack[n - 1])); }
        } else if (op === 'Tj' || op === "'" || op === '"') {
          if (n >= 1) {
            var sv = String(stack[n - 1]);
            var txt = sv.charAt(0) === '<' ? decodeHex(sv, fontName, fonts) : decodeStr(sv, fontName, fonts);
            if (txt !== '') {
              var blanco = (fill[0] > 0.93 && fill[1] > 0.93 && fill[2] > 0.93) || renderMode === 3;
              runs.push({ X: x, Y: y, Text: txt, White: blanco, Font: fontName, Size: fontSize });
            }
            if (op !== 'Tj') { y += ty; }
          }
        } else if (op === 'TJ') {
          if (n >= 1 && typeof stack[n - 1] === 'string' && String(stack[n - 1]).indexOf('ARRAY:') === 0) {
            var arr = String(stack[n - 1]).slice(6);
            var txt2 = '';
            var itRx = /<[0-9A-Fa-f\s]*>|\((?:[^()\\]|\\.)*\)/g;
            var it;
            while ((it = itRx.exec(arr)) !== null) {
              txt2 += it[0].charAt(0) === '<'
                ? decodeHex(it[0], fontName, fonts)
                : decodeStr(it[0], fontName, fonts);
            }
            if (txt2 !== '') {
              var blanco2 = (fill[0] > 0.93 && fill[1] > 0.93 && fill[2] > 0.93) || renderMode === 3;
              runs.push({ X: x, Y: y, Text: txt2, White: blanco2, Font: fontName, Size: fontSize });
            }
          }
        }
        stack.length = 0;
      }
      return runs;
    }

    // ---- agrupar por linea (igual que PdfExtractor) ----
    async function paginas(progreso) {
      var salida = [];
      for (var pi = 0; pi < pageObjs.length; pi++) {
        var pn = pageObjs[pi];
        var runs = await extractPage(pn);
        if (progreso) { progreso(pi + 1, pageObjs.length); }

        runs.sort(function (a, b) {
          if (a.Y !== b.Y) { return a.Y - b.Y; }
          return a.X - b.X;
        });

        var groups = [];
        for (var ri = 0; ri < runs.length; ri++) {
          var r = runs[ri];
          var placed = false;
          for (var gi = groups.length - 1; gi >= 0; gi--) {
            var g = groups[gi];
            if (Math.abs(g.Y - r.Y) <= 2.5) { g.Runs.push(r); placed = true; break; }
            if (g.Y < r.Y - 2.5) { break; }
          }
          if (!placed) { groups.push({ Y: r.Y, Runs: [r] }); }
        }

        groups.sort(function (a, b) { return b.Y - a.Y; });

        var items = [];
        for (var gj = 0; gj < groups.length; gj++) {
          var gr = groups[gj];
          gr.Runs.sort(function (a, b) { return a.X - b.X; });
          var sb = '';
          var prevEnd = null;
          var blanco = true;
          for (var rj = 0; rj < gr.Runs.length; rj++) {
            var run = gr.Runs[rj];
            if (prevEnd != null) {
              var gap = run.X - prevEnd;
              if (gap > 0.75 * run.Size) { sb += ' '; }
            }
            sb += run.Text;
            prevEnd = run.X + 0.5 * run.Size * run.Text.length;
            if (!run.White) { blanco = false; }
          }
          var limpio = sb.replace(/\s+/g, ' ').trim();
          if (blanco || limpio === '') { continue; }
          items.push({
            Y: Math.round(gr.Y * 10) / 10,
            X: Math.round(gr.Runs[0].X * 10) / 10,
            Text: limpio
          });
        }
        salida.push({ Page: pi + 1, Items: items });
      }
      return salida;
    }

    return { objs: objs, streams: streams, paginas: paginas, totalPaginas: pageObjs.length };
  }

  // ==========================================================
  //  Notas de Odoo (port de PdfText.ps1)
  // ==========================================================

  var UNIDAD_RX = 'Unidades|Unidad|Unid\\.?|Un\\.?|Kg\\.?|Kilos?|Kgr?s?\\.?|Lts?\\.?|Litros?|L\\.?|Grs?\\.?|Gramos?|Ml\\.?|ml';
  var PROD_RX = new RegExp(
    '^(?<c1>[\\d.,]+)(?:\\s*/\\s*(?<c2>[\\d.,]+))?\\s*(?<u1>' + UNIDAD_RX + ')?' +
    '\\s*(?:/\\s*(?<u2>' + UNIDAD_RX + '))?\\s*(?<desc>.*)$', 'i');

  function str(v) { return v == null ? '' : String(v); }

  function notaDesdePagina(pagina) {
    var items = pagina.Items;
    if (!items || items.length < 3) { return null; }

    var nota = {
      Pagina: pagina.Page, Archivo: '', Fecha: '', FechaCanonica: '', Escuela: '', Direccion: '', Ruta: '',
      DmcLabel: '', CuposDMC: null, Tipo: '', CuposTipo: null,
      G1: [], G2: [], EsPrincipal: true, Etiqueta: ''
    };

    var idxInicio = 0;
    if (/^(\d{1,2}\s+\d{1,2}\s+\d{4}|\d{4}\s+\d{4})$/.test(items[0].Text)) {
      nota.Fecha = items[0].Text;
      nota.FechaCanonica = fechaCanonica(items[0].Text, 'dmy');
      idxInicio = 1;
    }
    if (items.length > idxInicio) { nota.Escuela = items[idxInicio].Text; }
    if (items.length > idxInicio + 1) { nota.Direccion = items[idxInicio + 1].Text; }
    if (items.length > idxInicio + 2) { nota.Ruta = items[idxInicio + 2].Text; }

    var inicioCuerpo = items.length;
    for (var i = idxInicio + 1; i < items.length; i++) {
      var t = items[i].Text;
      if (/^CUPOS\b/.test(t)) { inicioCuerpo = i; break; }
      var m = PROD_RX.exec(t);
      if (m && m.groups.c1 !== '' && m.groups.u1) { inicioCuerpo = i; break; }
    }

    var gaps = [];
    var ultimoY = null;
    for (var gi = inicioCuerpo; gi < items.length; gi++) {
      var tg = items[gi].Text;
      var mg = PROD_RX.exec(tg);
      if (mg && mg.groups.u1) {
        if (ultimoY != null) {
          var gapG = Math.abs(items[gi].Y - ultimoY);
          if (gapG > 0.5 && gapG < 400) { gaps.push(gapG); }
        }
        ultimoY = items[gi].Y;
      }
    }
    var gapTipico = 24;
    if (gaps.length >= 2) {
      gaps.sort(function (a, b) { return a - b; });
      gapTipico = gaps[Math.floor(gaps.length / 2)];
    }
    var umbralCont = Math.max(2, gapTipico * 0.72);

    var modo = 'g1';
    var ultimo = null;
    var prevY = null;

    for (var bi = inicioCuerpo; bi < items.length; bi++) {
      var tb = items[bi].Text;
      var yb = items[bi].Y;
      var gap = prevY != null ? Math.abs(yb - prevY) : 999;
      prevY = yb;

      if (/^CUPOS\s+DMC\b/.test(tb)) {
        var mnum = /([\d.,]+)\s*$/.exec(tb);
        if (mnum) { nota.CuposDMC = convertirNumero(mnum[1]); }
        nota.DmcLabel = tb.replace(/\s*[\d.,]+\s*$/, '').trim();
        modo = 'g2';
        ultimo = null;
        continue;
      }
      if (/^CUPOS\b/.test(tb)) {
        var mnum2 = /([\d.,]+)\s*$/.exec(tb);
        if (mnum2) { nota.CuposTipo = convertirNumero(mnum2[1]); }
        nota.Tipo = tb.replace(/^CUPOS\s*/, '').replace(/\s*[\d.,]+\s*$/, '').trim();
        ultimo = null;
        continue;
      }
      if (tb.charAt(0) === '.') { continue; }

      // Lineas de ingredientes ("- Masa de Tarta", "-Pan negro"): se
      // agregan a la descripcion del producto anterior para mostrar la
      // descripcion completa (ej. "Tarta ... compuesta por:").
      if (tb.charAt(0) === '-') {
        if (ultimo != null) {
          var ing = tb.replace(/^-\s*/, '').trim();
          if (ing !== '') {
            ultimo.Producto = (ultimo.Producto + ' - ' + ing).trim();
          }
        }
        continue;
      }

      if (gap < umbralCont && ultimo != null) {
        ultimo.Producto = (ultimo.Producto + ' ' + tb).trim();
        continue;
      }

      var mp = PROD_RX.exec(tb);
      var item;
      if (mp && mp.groups.c1 !== '') {
        item = {
          Cantidad: mp.groups.c1 || '',
          Cantidad2: mp.groups.c2 || '',
          Unidad: mp.groups.u1 || '',
          Unidad2: mp.groups.u2 || '',
          Producto: (mp.groups.desc || '').trim()
        };
      } else {
        item = { Cantidad: '', Cantidad2: '', Unidad: '', Unidad2: '', Producto: tb };
      }

      var prod = String(item.Producto).trim();
      if (prod === '') { continue; }
      if (!/[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]/.test(prod)) { continue; }
      if (modo === 'g1') { nota.G1.push(item); } else { nota.G2.push(item); }
      ultimo = item;
    }

    var tipoNorm = removeDiacritics(nota.Tipo).toUpperCase().trim();
    var dmcNorm = removeDiacritics(nota.DmcLabel).toUpperCase().trim();
    var validos = { '': 1, 'DMC': 1, 'VIANDA': 1, 'COMEDOR': 1, 'LISTO CONSUMO': 1, 'SAM LANUS': 1 };
    var especial = !validos[tipoNorm];
    if (dmcNorm !== 'CUPOS DMC' && dmcNorm !== '') { especial = true; }
    nota.EsPrincipal = !especial;
    nota.Etiqueta = (dmcNorm !== 'CUPOS DMC' && dmcNorm !== '') ? nota.DmcLabel : nota.Tipo;

    return nota;
  }

  function notasUnicas(notas) {
    // Las copias exactas de una misma nota de Odoo se distinguen por
    // escuela, direccion, fecha, cupos/tipo y la lista completa de
    // productos. Si la lista cambia, es otra nota (puede ser otro menu
    // del mismo colegio) y debe conservarse para no ocultar diferencias.
    var vistas = {};
    var out = [];
    notas.forEach(function (n) {
      var firma = '';
      [n.G1, n.G2].forEach(function (g) {
        g.forEach(function (it) {
          firma += str(it.Cantidad) + '|' + str(it.Cantidad2) + '|' + str(it.Unidad) + '|' +
            str(it.Unidad2) + '|' + str(it.Producto) + ';';
        });
      });
      var clave = [
        nombreClave(n.Escuela), direccionNorm(n.Direccion), str(n.Fecha),
        textoNorm(n.DmcLabel), str(n.CuposDMC), textoNorm(n.Tipo), str(n.CuposTipo), firma
      ].join('|');
      if (vistas[clave]) { return; }
      vistas[clave] = 1;
      out.push(n);
    });
    return out;
  }

  // ==========================================================
  //  Emparejar escuelas con notas
  // ==========================================================

  function puntajeNombre(base, odoo) {
    var ka = nombreClave(base), kb = nombreClave(odoo);
    if (ka === '' || kb === '') { return 0; }
    if (ka === kb) { return 100; }

    var ba = nombreSinParentesis(base), bb = nombreSinParentesis(odoo);
    if (ba !== '' && ba === bb) { return 92; }

    var pa = palabras(base), pb = palabras(odoo);
    if (pa.length && pb.length) {
      var sa = {}, sb = {};
      pa.forEach(function (x) { sa[x] = 1; });
      pb.forEach(function (x) { sb[x] = 1; });
      var inter = 0;
      Object.keys(sa).forEach(function (x) { if (sb[x]) { inter++; } });
      if (inter > 0) {
        if (inter === Object.keys(sa).length && inter === Object.keys(sb).length) { return 88; }
        var menor = Math.min(Object.keys(sa).length, Object.keys(sb).length);
        if (inter === menor && menor >= 2) { return 80; }
      }
    }

    if (ba.length >= 4 && bb.length >= 4) {
      if (bb.indexOf(ba + ' ') === 0 || ba.indexOf(bb + ' ') === 0) { return 74; }
      if (bb.indexOf(ba) >= 0 || ba.indexOf(bb) >= 0) { return 70; }
    }
    return 0;
  }

  function findEscuelasOdoo(filas, notas) {
    var principales = notas.filter(function (n) { return n.EsPrincipal; });
    var candidatos = [];

    filas.forEach(function (f, fi) {
      principales.forEach(function (n, ni) {
        var p = puntajeNombre(f.Escuela, n.Escuela);
        if (p <= 0) { return; }
        var dmcIgual = testNumeroIgual(convertirNumero(f.Dmc), convertirNumero(n.CuposDMC)) ? 1 : 0;
        candidatos.push({ Fila: f, Nota: n, Puntaje: p, DmcIgual: dmcIgual, fi: fi, ni: ni });
      });
    });

    candidatos.sort(function (a, b) {
      if (b.Puntaje !== a.Puntaje) { return b.Puntaje - a.Puntaje; }
      if (b.DmcIgual !== a.DmcIgual) { return b.DmcIgual - a.DmcIgual; }
      if (a.fi !== b.fi) { return a.fi - b.fi; }
      return a.ni - b.ni;
    });

    var usadas = [];
    var asignadas = {};
    function claveFila(f) { return f.Clave == null ? ('0#' + f.Codigo) : String(f.Clave); }
    candidatos.forEach(function (c) {
      var k = claveFila(c.Fila);
      if (Object.prototype.hasOwnProperty.call(asignadas, k)) { return; }
      if (usadas.indexOf(c.Nota) >= 0) { return; }
      usadas.push(c.Nota);
      asignadas[k] = c;
    });

    var sinNota = filas.filter(function (f) {
      return !Object.prototype.hasOwnProperty.call(asignadas, claveFila(f));
    });
    var sobrantes = principales.filter(function (n) { return usadas.indexOf(n) < 0; });

    return { Asignadas: asignadas, SinNota: sinNota, Sobrantes: sobrantes };
  }

  // ==========================================================
  //  Comparacion de productos y armado del resultado
  // ==========================================================

  function paresProductos(itemsE, itemsO) {
    var candidatos = [];
    for (var i = 0; i < itemsE.length; i++) {
      for (var j = 0; j < itemsO.length; j++) {
        var s = similitudProducto(itemsE[i].Producto, itemsO[j].Producto);
        if (s <= 0) { continue; }
        var bonus = 0;
        // Si la descripcion coincide, preferir el producto que tambien
        // coincide en cantidad/unidad. Es clave cuando el PDF mezcla
        // merienda y almuerzo y hay dos "Fruta" con cantidades distintas.
        if (s >= 0.5 && testCantidadItemIgual(itemsE[i], itemsO[j])) { bonus += 0.12; }
        if (s >= 0.5 && unidadNorm(unidadTexto(itemsE[i])) === unidadNorm(unidadTexto(itemsO[j]))) { bonus += 0.03; }
        candidatos.push({ I: i, J: j, Score: s + bonus });
      }
    }

    candidatos.sort(function (a, b) {
      if (b.Score !== a.Score) { return b.Score - a.Score; }
      if (a.I !== b.I) { return a.I - b.I; }
      return a.J - b.J;
    });

    var usadoE = {}, usadoO = {}, mapa = {};
    for (var c = 0; c < candidatos.length; c++) {
      var cand = candidatos[c];
      if (cand.Score < 0.5) { break; }
      if (usadoE[cand.I] || usadoO[cand.J]) { continue; }
      usadoE[cand.I] = 1;
      usadoO[cand.J] = 1;
      mapa[cand.I] = cand.J;
    }

    function sinCantidad(it) {
      return str(it.Cantidad).trim() === '' && str(it.Cantidad2).trim() === '';
    }

    for (var i2 = 0; i2 < itemsE.length; i2++) {
      if (usadoE[i2]) { continue; }
      if (!sinCantidad(itemsE[i2])) { continue; }
      var pe = palabras(itemsE[i2].Producto);
      if (!pe.length) { continue; }
      for (var j2 = 0; j2 < itemsO.length; j2++) {
        if (usadoO[j2]) { continue; }
        if (!sinCantidad(itemsO[j2])) { continue; }
        var po = palabras(itemsO[j2].Producto);
        if (!po.length) { continue; }
        if (pe[0] === po[0]) {
          usadoE[i2] = 1;
          usadoO[j2] = 1;
          mapa[i2] = j2;
          break;
        }
      }
    }

    // Tercera pasada: mismo producto con singular/plural o palabras cortas
    // (Huevo/Huevos, Ajo). Antes quedaban como faltantes en ambos lados.
    for (var i3 = 0; i3 < itemsE.length; i3++) {
      if (usadoE[i3]) { continue; }
      var ce = claveEmparejeProducto(itemsE[i3].Producto);
      if (!ce) { continue; }
      for (var j3 = 0; j3 < itemsO.length; j3++) {
        if (usadoO[j3]) { continue; }
        var co = claveEmparejeProducto(itemsO[j3].Producto);
        if (!co || co !== ce) { continue; }
        usadoE[i3] = 1;
        usadoO[j3] = 1;
        mapa[i3] = j3;
        break;
      }
    }

    var soloExcel = [], soloOdoo = [];
    for (var ie = 0; ie < itemsE.length; ie++) {
      if (!Object.prototype.hasOwnProperty.call(mapa, ie)) { soloExcel.push(ie); }
    }
    for (var io = 0; io < itemsO.length; io++) {
      if (!usadoO[io]) { soloOdoo.push(io); }
    }

    return { Mapa: mapa, SoloExcel: soloExcel, SoloOdoo: soloOdoo };
  }

  // La leyenda de envio ("Enviada el 30/11/2026", "Azucar 01-12-2026")
  // no es parte del producto: se saca del texto que se muestra.
  function productoVisible(texto) {
    var t = str(texto).replace(/\s+/g, ' ').trim();
    t = t.replace(/\s*\(?ENVIAD[OA]S?\s*EL.*$/i, '');
    t = t.replace(/\s+\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\s*$/i, '');
    return t.trim();
  }

  function datosItem(item) {
    if (!item) { return null; }
    var partes = [];
    var c1 = item.Cantidad;
    var txt = typeof c1 === 'number' ? formatNumero(c1) : str(c1).trim();
    var c2 = str(item.Cantidad2).trim();
    if (txt !== '') { partes.push(c2 !== '' ? txt + '/' + c2 : txt); }
    return {
      cantidad: partes.join(' '),
      unidad: unidadTexto(item).trim(),
      producto: productoVisible(item.Producto)
    };
  }

  function bloqueRemito(nombre, items, lado) {
    var filas = [];
    (items || []).forEach(function (it) {
      var datos = datosItem(it);
      filas.push({
        izq: lado === 'izq' ? datos : null,
        der: lado === 'izq' ? null : datos,
        difDesc: false,
        difUni: false,
        difCant: false,
        estado: 'IGUAL'
      });
    });
    return { nombre: nombre, filas: filas };
  }

  function textoVisible(item) {
    var partes = [];
    var c1 = item.Cantidad;
    var txt = typeof c1 === 'number' ? formatNumero(c1) : str(c1).trim();
    var c2 = str(item.Cantidad2).trim();
    if (txt !== '') { partes.push(c2 !== '' ? txt + '/' + c2 : txt); }
    var u = unidadTexto(item);
    if (str(u).trim() !== '') { partes.push(u); }
    partes.push(productoVisible(item.Producto));
    return partes.join(' ').trim();
  }

  function textoComparable(texto) {
    return str(texto).replace(/\s+/g, ' ').trim();
  }

  // Para comparar descripciones no cuentan los espacios (el PDF los
  // agrega o quita: "Mate Cocido" = "Matecocido") ni las mayusculas.
  // Si cuentan los acentos y la puntuacion.
  // Ademas se aplican equivalencias de productos escritos de otra
  // forma (por ejemplo, Queso Cremoso = Queso Fresco).
  function textoComparableClave(texto) {
    var t = productoVisible(texto).replace(/\s+/g, '').toUpperCase();
    t = t.replace(/QUESOCREMOSO/g, 'QUESOFRESCO');
    // Mismo producto escrito de otra forma:
    //   Tomate = Tomate Fresco
    //   Aceite de girasol = Aceite Girasol
    //   Nuevo Corazon = Nuevo Corazón (solo en este producto)
    t = t.replace(/TOMATEFRESCO/g, 'TOMATE');
    t = t.replace(/ACEITEDEGIRASOL/g, 'ACEITEGIRASOL');
    t = t.replace(/NUEVOCORAZ.N/g, 'NUEVOCORAZON');
    // La leyenda "(Enviado el ...)" / "enviada el ..." es una nota de
    // envio, no parte del producto: se ignora para poder comparar.
    t = t.replace(/\(?ENVIAD[OA]S?\s*EL.*$/, '');
    // El PDF tambien puede imprimir solo la fecha al final ("Azucar
    // 01-12-2026"): tambien es una nota, no parte de la descripcion.
    t = t.replace(/\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\s*$/, '');
    return t.replace(/\s+/g, '');
  }

  function compararTodo(fuentes, filasBaseDatos, notas) {
    // `fuentes` es la lista de libros Excel cargados (uno o varios).
    // Cada fila sabe de que libro viene (Fuente) y tiene una Clave unica.
    var filas = [];
    var detalles = [];
    var conDiferencias = {};
    var claveActual = '';

    function Agregar(codigo, escuela, seccion, concepto, excel, odoo, estado) {
      filas.push({
        Clave: claveActual,
        Codigo: codigo,
        Escuela: str(escuela),
        Seccion: seccion,
        Concepto: concepto,
        Excel: str(excel),
        Odoo: str(odoo),
        Estado: estado
      });
    }

    function marcar(codigo) { conDiferencias[codigo] = 1; }

    // Direccion tal como se compara: calle (B11) + localidad (F11), que es
    // lo que el PDF de Odoo imprime en una sola linea.
    function direccionTextoImp(imp) {
      var calle = repararMojibake(str(imp.Direccion)).trim();
      var loc = repararMojibake(str(imp.Localidad)).trim();
      return (calle + ' ' + loc).trim();
    }

    // Tipo de servicio de una nota, normalizado y con DMC por defecto.
    function tipoNormNota(n) {
      var t = textoNorm(n.Tipo);
      return t === '' ? 'DMC' : t;
    }

    // La nota de Odoo solo trae cupos del tipo que declara, por eso cada
    // tipo recibe su valor y los otros quedan vacios.
    function cuposDeTipo(n) {
      var t = tipoNormNota(n);
      var v = formatNumero(convertirNumero(n.CuposTipo));
      return {
        vianda: t === 'VIANDA' ? v : '',
        comedor: t === 'COMEDOR' ? v : '',
        listo: t === 'LISTO CONSUMO' ? v : ''
      };
    }

    var impresion = {};
    filasBaseDatos.forEach(function (f) {
      claveActual = str(f.Clave);
      try {
        var fuente = fuentes[Number(f.Fuente) || 0] || {};
        impresion[f.Clave] = impresionDatos(fuente.libro, f.Codigo);
      } catch (e) {
        impresion[f.Clave] = null;
        Agregar(f.Codigo, f.Escuela, 'Aviso', 'Hoja IMPRESION', '', '',
          'No se pudo leer el remito: ' + (e && e.message ? e.message : e));
      }
    });

    var match = findEscuelasOdoo(filasBaseDatos, notas);

    filasBaseDatos.forEach(function (f) {
      claveActual = str(f.Clave);
      var imp = impresion[f.Clave];
      var asig = match.Asignadas[f.Clave];

      var det = {
        clave: str(f.Clave),
        archivo: (fuentes[Number(f.Fuente) || 0] || {}).nombre || '',
        codigo: f.Codigo,
        escuela: str(f.Escuela),
        estado: 'OK',
        modalidad: str(f.Modalidad),
        dmcExcel: formatNumero(convertirNumero(f.Dmc)),
        dmcOdoo: '',
        tipoExcel: str(f.Modalidad),
        tipoOdoo: '',
        cuposExcel: '',
        cuposOdoo: '',
        viandaExcel: formatNumero(convertirNumero(f.Vianda)),
        viandaOdoo: '',
        comedorExcel: formatNumero(convertirNumero(f.Comedor)),
        comedorOdoo: '',
        listoExcel: formatNumero(convertirNumero(f.Listo)),
        listoOdoo: '',
        fechaExcel: imp ? str(imp.FechaCanonica) : '',
        fechaOdoo: '',
        fechaIgual: true,
        direccionExcel: imp ? direccionTextoImp(imp) : '',
        direccionOdoo: '',
        direccionIgual: true,
        sinCuposOdoo: false,
        pagina: 0,
        bloques: [],
        diferencias: [],
        dietas: []
      };
      detalles.push(det);

      if (imp) {
        if (nombreClave(imp.Escuela) !== nombreClave(f.Escuela)) {
          Agregar(f.Codigo, f.Escuela, 'Aviso', 'Escuela en IMPRESION', f.Escuela, imp.Escuela, 'DIFERENCIA');
        }
        if (!testNumeroIgual(convertirNumero(f.Dmc), convertirNumero(imp.Dmc))) {
          Agregar(f.Codigo, f.Escuela, 'Aviso', 'DMC en IMPRESION',
            formatNumero(convertirNumero(f.Dmc)), formatNumero(convertirNumero(imp.Dmc)), 'DIFERENCIA');
        }
      }

      if (!asig) {
        det.estado = 'SIN NOTA';
        if (imp) {
          det.bloques.push(bloqueRemito('Merienda', imp.G1, 'izq'));
          det.bloques.push(bloqueRemito('Almuerzo/Vianda', imp.G2, 'izq'));
        }
        Agregar(f.Codigo, f.Escuela, 'Cupos', 'Nota en Odoo',
          'DMC ' + formatNumero(convertirNumero(f.Dmc)), '', 'FALTA EN ODOO');
        marcar(f.Codigo);
        return;
      }

      var n = asig.Nota;
      var dmcExcel = convertirNumero(f.Dmc);
      var dmcOdoo = convertirNumero(n.CuposDMC);

      // Remitos como el de Lomas no imprimen cupos, DMC ni modalidad:
      // en ese caso no se comparan esos datos (se muestran con "—").
      var sinCuposOdoo = !(
        str(n.CuposDMC).trim() !== '' ||
        str(n.DmcLabel).trim() !== '' ||
        str(n.Tipo).trim() !== '' ||
        (n.G2 && n.G2.length > 0)
      );
      det.sinCuposOdoo = sinCuposOdoo;

      // Cupos del Excel segun su modalidad, aunque el PDF no los imprima.
      var tipoExcelBase = textoNorm(f.Modalidad);
      if (tipoExcelBase === '') { tipoExcelBase = 'DMC'; }
      var cuposExcel = null;
      if (tipoExcelBase === 'VIANDA') { cuposExcel = convertirNumero(f.Vianda); }
      else if (tipoExcelBase === 'COMEDOR') { cuposExcel = convertirNumero(f.Comedor); }
      else if (tipoExcelBase === 'LISTO CONSUMO') { cuposExcel = convertirNumero(f.Listo); }
      else if (tipoExcelBase === 'SAM LANUS') { cuposExcel = convertirNumero(f.Sam); }
      det.cuposExcel = formatNumero(cuposExcel);

      // --- fecha y direccion del remito ---
      det.fechaOdoo = fechaCanonica(n.Fecha, 'dmy');
      det.direccionOdoo = repararMojibake(str(n.Direccion));
      if (imp) {
        if (det.fechaExcel !== '' && det.fechaOdoo !== '' && det.fechaExcel !== det.fechaOdoo) {
          det.fechaIgual = false;
          Agregar(f.Codigo, f.Escuela, 'Datos', 'Fecha',
            det.fechaExcel, det.fechaOdoo, 'DIFERENCIA');
          marcar(f.Codigo);
        }
        var dirE = direccionNorm(det.direccionExcel);
        var dirO = direccionNorm(det.direccionOdoo);
        if (dirE !== '' && dirO !== '' && dirE !== dirO) {
          det.direccionIgual = false;
          Agregar(f.Codigo, f.Escuela, 'Datos', 'Direccion',
            det.direccionExcel, det.direccionOdoo, 'DIFERENCIA');
          marcar(f.Codigo);
        }
      }

      if (!sinCuposOdoo) {
        if (!testNumeroIgual(dmcExcel, dmcOdoo)) {
          Agregar(f.Codigo, f.Escuela, 'Cupos', 'DMC',
            formatNumero(dmcExcel), formatNumero(dmcOdoo), 'DIFERENCIA');
          marcar(f.Codigo);
        }

        var tipoExcel = textoNorm(f.Modalidad);
        var tipoOdoo = textoNorm(n.Tipo);
        if (tipoOdoo === '') { tipoOdoo = 'DMC'; }
        if (tipoExcel === '') { tipoExcel = 'DMC'; }
        if (tipoExcel !== tipoOdoo) {
          Agregar(f.Codigo, f.Escuela, 'Cupos', 'Tipo de servicio', f.Modalidad, n.Tipo, 'DIFERENCIA');
          marcar(f.Codigo);
        }

        var cuposOdoo = convertirNumero(n.CuposTipo);
        if (!testNumeroIgual(cuposExcel, cuposOdoo)) {
          Agregar(f.Codigo, f.Escuela, 'Cupos', 'Cupos ' + f.Modalidad,
            formatNumero(cuposExcel), formatNumero(cuposOdoo), 'DIFERENCIA');
          marcar(f.Codigo);
        }

        det.dmcOdoo = formatNumero(dmcOdoo);
        det.cuposOdoo = formatNumero(cuposOdoo);
        det.tipoOdoo = str(n.Tipo) === '' ? 'DMC' : str(n.Tipo);
        if (det.tipoExcel === '') { det.tipoExcel = 'DMC'; }
        var cuposTipos = cuposDeTipo(n);
        det.viandaOdoo = cuposTipos.vianda;
        det.comedorOdoo = cuposTipos.comedor;
        det.listoOdoo = cuposTipos.listo;
      }
      det.pagina = Number(n.Pagina) || 0;

      if (!imp) { return; }

      // Si el PDF no separa grupos (no trae "CUPOS DMC"), todos los
      // productos del Excel (merienda + almuerzo) se comparan juntos
      // contra todos los del PDF.
      var bloquesProductos = sinCuposOdoo
        ? [{ nombre: 'Productos', excel: (imp.G1 || []).concat(imp.G2 || []), odoo: (n.G1 || []).concat(n.G2 || []) }]
        : [
          { nombre: 'Merienda', excel: imp.G1, odoo: n.G1 },
          { nombre: 'Almuerzo/Vianda', excel: imp.G2, odoo: n.G2 }
        ];

      bloquesProductos.forEach(function (bloque) {
        var itemsE = bloque.excel || [];
        var itemsO = bloque.odoo || [];
        var pares = paresProductos(itemsE, itemsO);
        var filasBloque = [];

        Object.keys(pares.Mapa).map(Number).sort(function (a, b) { return a - b; }).forEach(function (i) {
          var j = pares.Mapa[i];
          var ie = itemsE[i];
          var io = itemsO[j];

          var dDesc = textoComparableClave(ie.Producto) !== textoComparableClave(io.Producto);
          if (dDesc) {
            Agregar(f.Codigo, f.Escuela, bloque.nombre, 'Descripcion',
              productoVisible(ie.Producto), productoVisible(io.Producto), 'DIFERENCIA');
            marcar(f.Codigo);
          }

          var ue = unidadNorm(unidadTexto(ie));
          var uo = unidadNorm(unidadTexto(io));
          var dUni = ue !== uo;
          if (dUni) {
            Agregar(f.Codigo, f.Escuela, bloque.nombre, 'Unidad de medida',
              unidadTexto(ie), unidadTexto(io), 'DIFERENCIA');
            marcar(f.Codigo);
          }

          var dCant = !testCantidadItemIgual(ie, io);
          if (dCant) {
            Agregar(f.Codigo, f.Escuela, bloque.nombre, 'Cantidad',
              textoVisible(ie), textoVisible(io), 'DIFERENCIA');
            marcar(f.Codigo);
          }

          filasBloque.push({
            izq: datosItem(ie),
            der: datosItem(io),
            difDesc: dDesc,
            difUni: dUni,
            difCant: dCant,
            estado: (dDesc || dUni || dCant) ? 'DIFERENCIA' : 'IGUAL'
          });
        });

        pares.SoloExcel.forEach(function (i) {
          Agregar(f.Codigo, f.Escuela, bloque.nombre, 'Producto', textoVisible(itemsE[i]), '', 'FALTA EN ODOO');
          marcar(f.Codigo);
          filasBloque.push({
            izq: datosItem(itemsE[i]),
            der: null,
            difDesc: false, difUni: false, difCant: false,
            estado: 'FALTA EN ODOO'
          });
        });

        pares.SoloOdoo.forEach(function (j) {
          Agregar(f.Codigo, f.Escuela, bloque.nombre, 'Producto', '', textoVisible(itemsO[j]), 'FALTA EN EXCEL');
          marcar(f.Codigo);
          filasBloque.push({
            izq: null,
            der: datosItem(itemsO[j]),
            difDesc: false, difUni: false, difCant: false,
            estado: 'FALTA EN EXCEL'
          });
        });

        det.bloques.push({ nombre: bloque.nombre, filas: filasBloque });
      });
    });

    match.Sobrantes.forEach(function (n) {
      claveActual = 'solo-odoo#' + (Number(n.Pagina) || 0);
      var textoDet = '';
      if (n.CuposDMC != null && str(n.CuposDMC).trim() !== '') {
        textoDet = 'DMC ' + formatNumero(convertirNumero(n.CuposDMC));
      }
      if (str(n.Tipo).trim() !== '') {
        if (textoDet !== '') { textoDet += ' / '; }
        textoDet += n.Tipo + ' ' + formatNumero(convertirNumero(n.CuposTipo));
      }
      if (textoDet === '') { textoDet = 'Nota sin cupos impresos'; }
      Agregar(0, n.Escuela, 'Establecimiento', 'Solo en Odoo', '', textoDet, 'SOLO EN ODOO');

      var d = {
        clave: claveActual,
        codigo: 0,
        escuela: str(n.Escuela),
        estado: 'SOLO ODOO',
        modalidad: str(n.Tipo),
        dmcExcel: '',
        dmcOdoo: formatNumero(convertirNumero(n.CuposDMC)),
        tipoExcel: '',
        tipoOdoo: str(n.Tipo) === '' ? 'DMC' : str(n.Tipo),
        cuposExcel: '',
        cuposOdoo: formatNumero(convertirNumero(n.CuposTipo)),
        viandaExcel: '',
        viandaOdoo: cuposDeTipo(n).vianda,
        comedorExcel: '',
        comedorOdoo: cuposDeTipo(n).comedor,
        listoExcel: '',
        listoOdoo: cuposDeTipo(n).listo,
        fechaExcel: '',
        fechaOdoo: fechaCanonica(n.Fecha, 'dmy'),
        fechaIgual: true,
        direccionExcel: '',
        direccionOdoo: repararMojibake(str(n.Direccion)),
        direccionIgual: true,
        pagina: Number(n.Pagina) || 0,
        bloques: [],
        diferencias: [],
        dietas: [],
        sinCuposOdoo: true
      };
      d.bloques.push(bloqueRemito('Merienda', n.G1, 'der'));
      d.bloques.push(bloqueRemito('Almuerzo/Vianda', n.G2, 'der'));
      detalles.push(d);
    });

    var dietas = notas.filter(function (n) { return !n.EsPrincipal; });
    dietas.forEach(function (n) {
      claveActual = 'dieta#' + (Number(n.Pagina) || 0);
      var textoDet = 'DMC ' + formatNumero(convertirNumero(n.CuposDMC));
      if (str(n.CuposTipo).trim() !== '') {
        textoDet += ' / Cupos ' + formatNumero(convertirNumero(n.CuposTipo));
      }
      Agregar(0, n.Escuela, 'Dieta especial', n.Etiqueta, '', textoDet, 'AVISO');

      var clave = nombreClave(n.Escuela);
      for (var i = 0; i < detalles.length; i++) {
        if (nombreClave(detalles[i].escuela) !== clave) { continue; }
        detalles[i].dietas.push({
          etiqueta: str(n.Etiqueta),
          tipo: str(n.Tipo),
          dmc: formatNumero(convertirNumero(n.CuposDMC)),
          cupos: formatNumero(convertirNumero(n.CuposTipo)),
          pagina: Number(n.Pagina) || 0,
          bloques: [
            bloqueRemito('Merienda', n.G1, 'der'),
            bloqueRemito('Almuerzo/Vianda', n.G2, 'der')
          ]
        });
        break;
      }
    });

    detalles.forEach(function (d) {
      var mias = filas.filter(function (r) {
        if (d.clave) { return str(r.Clave) === str(d.clave); }
        return Number(r.Codigo) === Number(d.codigo) && str(r.Escuela) === str(d.escuela);
      });
      d.diferencias = mias;
      if (d.estado === 'OK' && mias.length > 0) { d.estado = 'DIFERENCIA'; }
    });

    detalles.sort(function (a, b) {
      var ka = claveOrden(a.escuela), kb = claveOrden(b.escuela);
      if (ka !== kb) { return ka < kb ? -1 : 1; }
      return (Number(a.codigo) || 0) - (Number(b.codigo) || 0);
    });

    return {
      filas: filas,
      detalle: detalles,
      conDiferencias: Object.keys(conDiferencias).length,
      sinNota: match.SinNota,
      sobrantes: match.Sobrantes,
      dietas: dietas
    };
  }

  // ==========================================================
  //  API publica
  // ==========================================================

  function fechaLocal() {
    var d = new Date();
    function dos(n) { return n < 10 ? '0' + n : '' + n; }
    return dos(d.getDate()) + '/' + dos(d.getMonth() + 1) + '/' + d.getFullYear() +
      ' ' + dos(d.getHours()) + ':' + dos(d.getMinutes());
  }

  async function comparar(opciones) {
    opciones = opciones || {};
    var progreso = opciones.onProgress || function () { };

    // Se pueden cargar varios Excel: cada uno se lee por separado y las
    // filas se unen en una sola lista (sin repetir colegios).
    var archivos = [];
    if (opciones.excelArchivos && opciones.excelArchivos.length) {
      archivos = opciones.excelArchivos.slice();
    } else if (opciones.excelBuffer) {
      archivos = [{ nombre: opciones.excelName || '', buffer: opciones.excelBuffer }];
    }
    // El Excel es opcional: sin el, todas las notas del PDF se muestran
    // como "Solo en Odoo" (util mientras llegan los Excel actualizados).
    var fuentes = [];
    var filas = [];
    var vistas = {};
    var repetidas = 0;
    for (var ai = 0; ai < archivos.length; ai++) {
      progreso('Leyendo el Excel ' + (ai + 1) + ' de ' + archivos.length + '...',
        0.02 + 0.09 * (ai / archivos.length));
      var libro = await abrirLibro(archivos[ai].buffer);
      fuentes.push({ nombre: archivos[ai].nombre || ('Excel ' + (ai + 1)), libro: libro });
      filasBase(libro, ai).forEach(function (f) {
        var k = nombreClave(f.Escuela);
        if (Object.prototype.hasOwnProperty.call(vistas, k)) { repetidas++; return; }
        vistas[k] = 1;
        filas.push(f);
      });
    }

    progreso('Leyendo el PDF...', 0.12);
    var pdf = await abrirPdf(opciones.pdfBuffer);

    var paginas = await pdf.paginas(function (p, t) {
      progreso('Extrayendo texto del PDF (' + p + ' de ' + t + ')...', 0.15 + 0.7 * (p / t));
    });

    progreso('Interpretando notas...', 0.87);
    var notas = [];
    paginas.forEach(function (p) {
      var n = notaDesdePagina(p);
      if (n && n.Escuela !== '') {
        n.Archivo = opciones.pdfName || '';
        notas.push(n);
      }
    });
    notas = notasUnicas(notas);

    progreso('Comparando remitos...', 0.93);
    var r = compararTodo(fuentes, filas, notas);

    var nombresExcel = fuentes.map(function (f) { return f.nombre; }).join(' + ');
    return {
      titulo: 'Remitos SAE vs Odoo',
      generado: 'Generado el ' + fechaLocal(),
      excel: opciones.excelName || nombresExcel,
      pdf: opciones.pdfName || '',
      resumen: {
        establecimientos: filas.length,
        conDiferencias: r.conDiferencias,
        sinDiferencias: filas.length - r.conDiferencias,
        sinNotaOdoo: r.sinNota.length,
        soloOdoo: r.sobrantes.length,
        dietas: r.dietas.length,
        filas: r.filas.length,
        excelArchivos: fuentes.length,
        excelRepetidas: repetidas
      },
      escuelas: r.detalle
    };
  }

  global.MotorRemitos = {
    comparar: comparar,
    _interno: {
      textoNorm: textoNorm,
      direccionNorm: direccionNorm,
      fechaCanonica: fechaCanonica,
      convertirNumero: convertirNumero,
      formatNumero: formatNumero,
      unidadNorm: unidadNorm,
      abrirLibro: abrirLibro,
      filasBase: filasBase,
      impresionDatos: impresionDatos,
      abrirPdf: abrirPdf,
      notaDesdePagina: notaDesdePagina,
      notasUnicas: notasUnicas,
      paresProductos: paresProductos,
      testCantidadItemIgual: testCantidadItemIgual,
      similitudProducto: similitudProducto,
      puntajeNombre: puntajeNombre,
      findEscuelasOdoo: findEscuelasOdoo,
      compararTodo: compararTodo
    }
  };

})(window);
