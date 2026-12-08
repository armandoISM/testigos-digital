// Lectura del "desglose Excel" de SIGNAM V2 y del Catálogo Admira.

export const CATEGORIAS = {
  videowall: 'Videowall',
  megamupi: 'Megamupi Digital',
  banner: 'Banner Digital',
  instore: 'Espectacular In-Store',
  outstore: 'Espectacular Out-Store',
};

// Tabla confirmada por Armando (7-dic-2026): soporte Liverpool → base de la plantilla.
const SOPORTE_A_CATEGORIA = {
  'VIDEO WALL CRIUS': 'videowall',
  'VIDEO WALL POSTER LED': 'videowall',
  'PANTALLAS CUADRADAS': 'videowall',
  'MEGA MUPI DIGITAL': 'megamupi',
  'BANNER DIGITAL': 'banner',
  'COLUMNA DIGITAL': 'instore',
  'LED ALTABRISA': 'instore',
  'LED VALLARTA': 'instore',
  'APARADOR INSURGENTES': 'outstore',
  'APARADOR POLANCO': 'outstore',
  'C&C MTY': 'outstore',
  'PANTALLAS LED ANTEA': 'outstore',
};

export function norm(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
}

/** Categoría (base de la plantilla) a partir del soporte y, si no se conoce, del circuito. */
export function categoriaDe(soporte, circuito) {
  const s = norm(soporte);
  if (SOPORTE_A_CATEGORIA[s]) return SOPORTE_A_CATEGORIA[s];
  const c = norm(circuito);
  if (c.startsWith('VIDEOWALL') || c.startsWith('VIDEO WALL')) return 'videowall';
  if (c.startsWith('MEGA MUPI')) return 'megamupi';
  if (c.includes('BANNER')) return 'banner';
  if (c.startsWith('ESPECTACULAR IN')) return 'instore';
  if (c.startsWith('ESPECTACULAR OUT')) return 'outstore';
  return null;
}

function findHeader(rows, required) {
  for (let i = 0; i < Math.min(rows.length, 15); i++) {
    const cells = (rows[i] || []).map(norm);
    if (required.every((r) => cells.includes(norm(r)))) return { index: i, cells };
  }
  return null;
}

function pick(cells, ...names) {
  for (const n of names) { const k = cells.indexOf(norm(n)); if (k >= 0) return k; }
  return -1;
}

function str(v) { return v == null ? '' : String(v).trim(); }

/** Formatos aceptados para fechas: 'AAAA-MM-DD' (de xlsx.js) o 'DD/MM/AAAA'. */
export function toISODate(v) {
  if (v == null || v === '') return '';
  const s = String(v).trim();
  let m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(s);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return '';
}

/** sheets → { campanas: [{ ekon, nombre, tipo, inicio, fin, filas }], avisos } */
export function parseDesglose(sheets) {
  const REQ = ['Nombre de campaña', 'Número de tienda', 'Nombre de tienda', 'Soporte Liverpool'];
  let sheet = null, header = null;
  for (const s of sheets) { const h = findHeader(s.rows, REQ); if (h) { sheet = s; header = h; break; } }
  if (!sheet) throw new Error('Este archivo no parece un desglose de SIGNAM: no encontré las columnas "Nombre de campaña", "Número de tienda", "Nombre de tienda" y "Soporte Liverpool".');
  const c = header.cells;
  const col = {
    ekon: pick(c, 'Número de campaña en Ekon', 'Numero de campaña en Ekon'),
    nombre: pick(c, 'Nombre de campaña'),
    tipo: pick(c, 'Tipo de campaña'),
    inicio: pick(c, 'Fecha de inicio'),
    fin: pick(c, 'Fecha de fin'),
    tienda: pick(c, 'Número de tienda', 'Numero de tienda'),
    nombreTienda: pick(c, 'Nombre de tienda'),
    soporte: pick(c, 'Soporte Liverpool'),
    tipoPantalla: pick(c, 'Tipo de pantalla'),
    modelo: pick(c, 'Modelo'),
    circuito: pick(c, 'Circuito'),
    resolucion: pick(c, 'Resolución', 'Resolucion'),
    formato: pick(c, 'Formato'),
    plataforma: pick(c, 'Nombre en plataforma'),
  };
  const get = (row, k) => (col[k] >= 0 ? row[col[k]] : null);
  const avisos = [];
  const porCampana = new Map();
  for (let i = header.index + 1; i < sheet.rows.length; i++) {
    const row = sheet.rows[i] || [];
    if (!row.some((v) => v !== null && v !== undefined && String(v).trim() !== '')) continue;
    const nombre = str(get(row, 'nombre'));
    const tienda = str(get(row, 'tienda'));
    if (!nombre || !tienda) { avisos.push('Fila ' + (i + 1) + ' sin campaña o sin número de tienda; la omití.'); continue; }
    const ekon = str(get(row, 'ekon'));
    const inicio = toISODate(get(row, 'inicio'));
    const fin = toISODate(get(row, 'fin'));
    const key = [ekon, nombre, inicio, fin].join('|');
    if (!porCampana.has(key)) porCampana.set(key, { ekon, nombre, tipo: str(get(row, 'tipo')), inicio, fin, filas: [] });
    porCampana.get(key).filas.push({
      tienda: String(Number(tienda)) === 'NaN' ? tienda : String(Number(tienda)),
      nombreTienda: str(get(row, 'nombreTienda')),
      soporte: norm(get(row, 'soporte')),
      tipoPantalla: str(get(row, 'tipoPantalla')),
      modelo: str(get(row, 'modelo')),
      circuito: str(get(row, 'circuito')),
      resolucion: str(get(row, 'resolucion')),
      formato: str(get(row, 'formato')),
      plataforma: str(get(row, 'plataforma')),
    });
  }
  const campanas = [...porCampana.values()];
  if (!campanas.length) throw new Error('El desglose no trae ninguna pantalla.');
  campanas.forEach((cp) => {
    if (!cp.inicio) avisos.push('La campaña "' + cp.nombre + '" no trae fecha de inicio legible.');
  });
  return { campanas, avisos };
}

/** Catálogo Admira (.xlsx) → [{ tienda, nombreTienda, soporte, circuito, modelo, resolucion, plataforma, articulo }] */
export function parseCatalogo(sheets) {
  const REQ = ['Numero de Tienda', 'Nombre de tienda', 'NORMALIZACION LIVERPOOL'];
  for (const s of sheets) {
    const h = findHeader(s.rows, REQ);
    if (!h) continue;
    const c = h.cells;
    const col = {
      tienda: pick(c, 'Numero de Tienda', 'Número de tienda'),
      nombreTienda: pick(c, 'Nombre de tienda'),
      soporte: pick(c, 'NORMALIZACION LIVERPOOL', 'Normalización Liverpool'),
      circuito: pick(c, 'CIRCUITO'),
      modelo: pick(c, 'Modelo'),
      resolucion: pick(c, 'RESOLUCION', 'Resolución'),
      plataforma: pick(c, 'Nombre en plataforma'),
      articulo: pick(c, 'ARTICULOS', 'Artículos'),
    };
    const out = [];
    for (let i = h.index + 1; i < s.rows.length; i++) {
      const row = s.rows[i] || [];
      const t = str(row[col.tienda]);
      if (!t) continue;
      out.push({
        tienda: String(Number(t)) === 'NaN' ? t : String(Number(t)),
        nombreTienda: str(row[col.nombreTienda]),
        soporte: norm(row[col.soporte]),
        circuito: col.circuito >= 0 ? str(row[col.circuito]) : '',
        modelo: col.modelo >= 0 ? str(row[col.modelo]) : '',
        resolucion: col.resolucion >= 0 ? str(row[col.resolucion]) : '',
        plataforma: col.plataforma >= 0 ? str(row[col.plataforma]) : '',
        articulo: col.articulo >= 0 ? str(row[col.articulo]) : '',
      });
    }
    if (out.length) return out;
  }
  throw new Error('No reconozco este catálogo: necesito las columnas "Numero de Tienda", "Nombre de tienda" y "NORMALIZACION LIVERPOOL".');
}

function tiendaNum(t) { const n = Number(t); return isNaN(n) ? 1e9 : n; }

/**
 * Convierte filas (una por pantalla) en pantallas con etiqueta cuando el soporte se repite
 * en la misma tienda. La etiqueta sale de lo que distingue a cada "Nombre en plataforma".
 */
export function construirPantallas(filas) {
  const grupos = new Map();
  filas.forEach((f) => {
    const k = f.tienda + '|' + f.soporte;
    if (!grupos.has(k)) grupos.set(k, []);
    grupos.get(k).push(f);
  });
  const out = [];
  for (const lista of grupos.values()) {
    const etiquetas = etiquetasDistintivas(lista.map((f) => f.plataforma));
    lista.forEach((f, i) => {
      out.push({
        tienda: f.tienda,
        nombreTienda: f.nombreTienda,
        soporte: f.soporte,
        circuito: f.circuito,
        modelo: f.modelo,
        resolucion: f.resolucion,
        plataforma: f.plataforma,
        etiqueta: lista.length > 1 ? etiquetas[i] : '',
        categoria: categoriaDe(f.soporte, f.circuito),
        manual: !!f.manual,
      });
    });
  }
  return ordenarPantallas(out);
}

export function etiquetasDistintivas(nombres) {
  const tokens = nombres.map((n) => String(n || '').toUpperCase().split(/[_\s]+/).filter(Boolean));
  if (tokens.length < 2 || tokens.some((t) => !t.length)) return nombres.map((_, i) => String(i + 1));
  let pref = 0;
  while (tokens.every((t) => t.length > pref && t[pref] === tokens[0][pref])) pref++;
  let res = tokens.map((t) => t.slice(pref).join(' '));
  if (res.some((r) => !r) || new Set(res).size !== res.length) res = nombres.map((_, i) => String(i + 1));
  return res;
}

export function ordenarPantallas(ps) {
  return ps.sort((a, b) => tiendaNum(a.tienda) - tiendaNum(b.tienda)
    || a.soporte.localeCompare(b.soporte)
    || String(a.etiqueta).localeCompare(String(b.etiqueta), 'es', { numeric: true }));
}

/** Recalcula etiquetas de una tienda+soporte después de agregar o quitar pantallas a mano. */
export function recalcularEtiquetas(pantallas) {
  const grupos = new Map();
  pantallas.forEach((p) => {
    const k = p.tienda + '|' + p.soporte;
    if (!grupos.has(k)) grupos.set(k, []);
    grupos.get(k).push(p);
  });
  for (const lista of grupos.values()) {
    if (lista.length === 1) { if (!lista[0].etiquetaManual) lista[0].etiqueta = ''; continue; }
    const et = etiquetasDistintivas(lista.map((p) => p.plataforma));
    lista.forEach((p, i) => { if (!p.etiquetaManual) p.etiqueta = et[i]; });
  }
  return pantallas;
}

// ---------- Nombres de carpetas ----------
const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

export function mesDe(isoDate) { return isoDate ? isoDate.slice(0, 7) : ''; }
export function nombreMes(mes) {
  const [y, m] = mes.split('-').map(Number);
  return mes + ' ' + MESES[m - 1];
}
export function fechaCorta(iso) { if (!iso) return ''; const [, m, d] = iso.split('-'); return d + '-' + m; }
export function fechaLarga(iso) { if (!iso) return ''; const [y, m, d] = iso.split('-'); return d + '/' + m + '/' + y; }

function limpiarNombre(s) { return String(s).replace(/[\\/]/g, '-').replace(/\s+/g, ' ').trim(); }

export function nombreCarpetaCampana(c) {
  return limpiarNombre(c.nombre + ' (' + fechaCorta(c.inicio) + ' al ' + fechaCorta(c.fin) + ')');
}
export function nombreCarpetaTienda(p) {
  return limpiarNombre(String(p.tienda).padStart(3, '0') + ' ' + p.nombreTienda);
}
export function nombreCarpetaPantalla(p) {
  return limpiarNombre(p.etiqueta ? p.soporte + ' · ' + p.etiqueta : p.soporte);
}
