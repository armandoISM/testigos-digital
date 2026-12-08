// Modelo de datos del panel y sincronización con Drive.
import { CONFIG } from './config.js';
import * as drive from './drive.js';

export const ESTADOS = {
  sinfoto: { label: 'Sin foto', cls: 'st-sinfoto' },
  revisar: { label: 'Por revisar', cls: 'st-revisar' },
  completa: { label: 'Completa', cls: 'st-completa' },
  regresar: { label: 'Regresar', cls: 'st-regresar' },
  nohay: { label: 'No hay', cls: 'st-nohay' },
};

export const SHOTS = {
  primer: { label: '1er shot', regla: '30 % o más' },
  segundo: { label: '2º shot', regla: 'más de 75 %' },
  entrega: { label: 'Entrega', regla: '100 %' },
};

export function nuevoData() {
  return { version: 1, settings: {}, campanas: [], registro: [] };
}

export function uid() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
}

export function fotosVivas(p) { return (p.fotos || []).filter((f) => !f.eliminada); }

export function estadoPantalla(p) {
  if (p.aprobada) return 'completa';
  const vivas = fotosVivas(p);
  if (p.estadoManual) {
    const nuevas = vivas.some((f) => f.vista > p.estadoManual.fecha);
    if (!nuevas) return p.estadoManual.tipo;
    return 'revisar';
  }
  return vivas.length ? 'revisar' : 'sinfoto';
}

export function stats(c) {
  const total = c.pantallas.length;
  const cuenta = { sinfoto: 0, revisar: 0, completa: 0, regresar: 0, nohay: 0 };
  c.pantallas.forEach((p) => { cuenta[estadoPantalla(p)]++; });
  const pct = total ? cuenta.completa / total : 0;
  return {
    total, cuenta, pct,
    listo: { primer: pct >= CONFIG.UMBRAL_1, segundo: pct > CONFIG.UMBRAL_2, entrega: total > 0 && cuenta.completa === total },
  };
}

/** Siguiente shot que ya se puede enviar y no está registrado. */
export function shotPendiente(c) {
  const s = stats(c);
  for (const k of ['entrega', 'segundo', 'primer']) {
    if (s.listo[k] && !(c.shots && c.shots[k])) return k;
  }
  return null;
}

export function registrar(data, evento) {
  data.registro.unshift(Object.assign({ fecha: new Date().toISOString() }, evento));
  if (data.registro.length > 5000) data.registro.length = 5000;
}

function esImagen(f) { return /^image\//.test(f.mimeType || ''); }

/**
 * Revisa en Drive las carpetas de una campaña y actualiza fotos, eliminadas y fotos fuera de lugar.
 * Devuelve { nuevas, eliminadas }.
 */
export async function sincronizarCampana(data, c) {
  const ahora = new Date().toISOString();
  const pantallaPorCarpeta = new Map(c.pantallas.map((p) => [p.folderId, p]));
  const tiendaPorCarpeta = new Map(Object.entries(c.tiendas || {}).map(([num, id]) => [id, num]));
  const carpetas = [c.folderId, ...tiendaPorCarpeta.keys(), ...pantallaPorCarpeta.keys()];
  const archivos = await drive.listChildren(carpetas);

  let nuevas = 0, eliminadas = 0;
  const vistosPorPantalla = new Map();
  const sueltas = [];
  for (const f of archivos) {
    if (f.mimeType === drive.FOLDER_MIME) continue;
    const parent = (f.parents || [])[0];
    if (pantallaPorCarpeta.has(parent)) {
      if (!vistosPorPantalla.has(parent)) vistosPorPantalla.set(parent, []);
      vistosPorPantalla.get(parent).push(f);
    } else {
      sueltas.push({ id: f.id, name: f.name, mimeType: f.mimeType, createdTime: f.createdTime, carpeta: parent, tienda: tiendaPorCarpeta.get(parent) || null });
    }
  }

  for (const p of c.pantallas) {
    const enDrive = (vistosPorPantalla.get(p.folderId) || []);
    const ids = new Set(enDrive.map((f) => f.id));
    p.fotos = p.fotos || [];
    p.otros = enDrive.filter((f) => !esImagen(f)).length;
    const conocidas = new Map(p.fotos.map((f) => [f.id, f]));
    for (const f of enDrive) {
      if (!esImagen(f)) continue;
      const k = conocidas.get(f.id);
      if (!k) {
        p.fotos.push({ id: f.id, name: f.name, createdTime: f.createdTime, vista: ahora, w: f.imageMediaMetadata && f.imageMediaMetadata.width, h: f.imageMediaMetadata && f.imageMediaMetadata.height });
        nuevas++;
        registrar(data, { tipo: 'foto_nueva', campana: c.id, pantalla: p.id, archivo: f.name, archivoId: f.id });
      } else if (k.eliminada) {
        delete k.eliminada; // reapareció (se restauró de la papelera)
        registrar(data, { tipo: 'foto_restaurada', campana: c.id, pantalla: p.id, archivo: f.name, archivoId: f.id });
      }
    }
    for (const f of p.fotos) {
      if (!f.eliminada && !ids.has(f.id)) {
        f.eliminada = ahora;
        eliminadas++;
        registrar(data, { tipo: 'foto_eliminada', campana: c.id, pantalla: p.id, archivo: f.name, archivoId: f.id });
        if (p.aprobada && p.aprobada.id === f.id) {
          p.aprobada = null;
          registrar(data, { tipo: 'aprobada_eliminada', campana: c.id, pantalla: p.id, archivo: f.name, archivoId: f.id });
        }
      }
    }
  }
  c.sueltas = sueltas;
  c.ultimaSync = ahora;
  return { nuevas, eliminadas, sueltas: sueltas.length };
}

export function etiquetaPantalla(p) {
  return p.etiqueta ? p.soporte + ' · ' + p.etiqueta : p.soporte;
}

export function campanaActiva(c) {
  return !(c.shots && c.shots.entrega);
}
