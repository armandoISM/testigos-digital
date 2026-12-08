// Genera la presentación de evidencias a partir de la plantilla de Armando.
/* global JSZip */
import { CATEGORIAS, fechaLarga } from './desglose.js';

const NS = {
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
};
const T_SLIDE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
const T_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const T_NOTES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide';
const CT_SLIDE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
const EMU = 914400;
const PT = 12700;

// Espacio para la foto (en pulgadas), a la derecha de los textos.
const AREA = { x: 4.70, y: 0.98, w: 8.25, h: 5.75 };

const PIC_STYLE =
  '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 16667"/></a:avLst></a:prstGeom><a:ln><a:noFill/></a:ln>' +
  '<a:effectLst><a:outerShdw blurRad="76200" dist="38100" dir="7800000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>' +
  '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="contrasting" dir="t"><a:rot lat="0" lon="0" rev="4200000"/></a:lightRig></a:scene3d>' +
  '<a:sp3d prstMaterial="plastic"><a:contourClr><a:srgbClr val="969696"/></a:contourClr></a:sp3d>';

export const TEXTO_PENDIENTE = 'TRABAJANDO EN ELLO';

function placeholderXml(id0) {
  return [
    '<p:sp><p:nvSpPr><p:cNvPr id="' + id0 + '" name="Pendiente fondo"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="4572000" y="1143000"/><a:ext cx="7223760" cy="4892040"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 2243"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="F7F7F9"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="D6D9E0"/></a:solidFill><a:prstDash val="dash"/></a:ln><a:effectLst><a:outerShdw blurRad="76200" dist="38100" dir="5400000" algn="bl" rotWithShape="0"><a:srgbClr val="BFC3CC"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst></p:spPr></p:sp>',
    '<p:sp><p:nvSpPr><p:cNvPr id="' + (id0 + 1) + '" name="Pendiente icono"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="7635240" y="2583180"/><a:ext cx="1097280" cy="822960"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 6667"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="B7BDC8"/></a:solidFill></a:ln></p:spPr></p:sp>',
    '<p:sp><p:nvSpPr><p:cNvPr id="' + (id0 + 2) + '" name="Pendiente sol"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="7781544" y="2711196"/><a:ext cx="201168" cy="201168"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="D6D9E0"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="B7BDC8"/></a:solidFill></a:ln></p:spPr></p:sp>',
    '<p:sp><p:nvSpPr><p:cNvPr id="' + (id0 + 3) + '" name="Pendiente montaña"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="7946136" y="2912364"/><a:ext cx="640080" cy="438912"/></a:xfrm><a:prstGeom prst="triangle"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="D6D9E0"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="B7BDC8"/></a:solidFill></a:ln></p:spPr></p:sp>',
    '<p:sp><p:nvSpPr><p:cNvPr id="' + (id0 + 4) + '" name="Pendiente texto"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="4572000" y="3726180"/><a:ext cx="7223760" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="es-MX" sz="1600" b="1" dirty="0"><a:solidFill><a:srgbClr val="9AA1AF"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>' + TEXTO_PENDIENTE + '</a:t></a:r></a:p></p:txBody></p:sp>',
  ];
}

function parse(text) {
  const d = new DOMParser().parseFromString(text, 'application/xml');
  if (d.getElementsByTagName('parsererror').length) throw new Error('La plantilla tiene un XML dañado.');
  return d;
}
function serialize(doc) { return new XMLSerializer().serializeToString(doc); }
function A(el, name) { return Array.from(el.getElementsByTagNameNS(NS.a, name)); }
function P(el, name) { return Array.from(el.getElementsByTagNameNS(NS.p, name)); }

function shapeText(sp) { return A(sp, 't').map((t) => t.textContent).join('').trim(); }
function normTxt(s) { return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim(); }

function resolveTarget(baseDir, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (baseDir + '/' + target).split('/');
  const out = [];
  for (const part of parts) { if (part === '..') out.pop(); else if (part && part !== '.') out.push(part); }
  return out.join('/');
}

// ---- Medida aproximada de texto para ajustar el tamaño de letra ----
function emWidth(text) {
  let w = 0;
  for (const ch of String(text)) {
    if (ch === ' ') w += 0.28;
    else if (/[MWÑ@]/.test(ch)) w += 0.9;
    else if (/[A-ZÁÉÍÓÚÜ&]/.test(ch)) w += 0.70;
    else if (/[0-9]/.test(ch)) w += 0.60;
    else if (/[a-záéíóúüñ]/.test(ch)) w += 0.55;
    else w += 0.35;
  }
  return w;
}
/** Tamaño (centésimas de punto) para que el texto quepa en una línea, entre min y base. */
function fitSize(text, boxEmu, baseHund, minHund) {
  const usablePt = boxEmu / PT - 16;
  const pt = Math.floor(usablePt / Math.max(emWidth(text), 1));
  return Math.max(minHund, Math.min(baseHund, pt * 100));
}

function setRunText(t, text) { t.textContent = text; }

/** Reemplaza todo el texto de una forma por líneas [{text, bold?, sz?}] conservando el formato del primer renglón. */
function setShapeLines(sp, lines) {
  const txBody = P(sp, 'txBody')[0];
  const paras = A(txBody, 'p');
  const p0 = paras[0];
  const r0 = A(p0, 'r')[0];
  const baseRPr = r0 ? A(r0, 'rPr')[0] : A(p0, 'endParaRPr')[0];
  const pPr = A(p0, 'pPr')[0];
  paras.forEach((p) => p.parentNode.removeChild(p));
  const doc = sp.ownerDocument;
  for (const line of lines) {
    const p = doc.createElementNS(NS.a, 'a:p');
    if (pPr) p.appendChild(pPr.cloneNode(true));
    const r = doc.createElementNS(NS.a, 'a:r');
    let rPr;
    if (baseRPr) {
      rPr = doc.createElementNS(NS.a, 'a:rPr');
      Array.from(baseRPr.attributes).forEach((at) => rPr.setAttribute(at.name, at.value));
      Array.from(baseRPr.childNodes).forEach((ch) => rPr.appendChild(ch.cloneNode(true)));
    } else {
      rPr = doc.createElementNS(NS.a, 'a:rPr');
      rPr.setAttribute('lang', 'es-MX');
    }
    rPr.removeAttribute('err');
    if (line.bold !== undefined) rPr.setAttribute('b', line.bold ? '1' : '0');
    if (line.sz) rPr.setAttribute('sz', String(line.sz));
    r.appendChild(rPr);
    const t = doc.createElementNS(NS.a, 'a:t');
    t.textContent = line.text;
    r.appendChild(t);
    p.appendChild(r);
    txBody.appendChild(p);
  }
}

function boxWidth(sp) {
  // Ojo: <a:ext uri="…"> de las extensiones también se llama "ext"; el tamaño está en a:xfrm/a:ext.
  const xfrm = A(sp, 'xfrm')[0];
  const ext = xfrm ? A(xfrm, 'ext')[0] : null;
  const cx = ext ? Number(ext.getAttribute('cx')) : 0;
  return cx > 0 ? cx : 3657600;
}

function maxShapeId(doc) {
  let max = 0;
  P(doc, 'cNvPr').forEach((n) => { max = Math.max(max, Number(n.getAttribute('id')) || 0); });
  return max;
}

function appendXml(spTree, xml) {
  const wrap = parse('<root xmlns:p="' + NS.p + '" xmlns:a="' + NS.a + '" xmlns:r="' + NS.r + '">' + xml + '</root>');
  Array.from(wrap.documentElement.childNodes).forEach((n) => spTree.appendChild(spTree.ownerDocument.importNode(n, true)));
}

// ---------------------------------------------------------------------------

/** Analiza la plantilla: portada + diapositivas base por categoría. */
export async function analizarPlantilla(buffer) {
  let zip;
  try { zip = await JSZip.loadAsync(buffer); } catch { throw new Error('La plantilla no es un archivo .pptx válido.'); }
  const presFile = zip.file('ppt/presentation.xml');
  if (!presFile) throw new Error('La plantilla no es un archivo .pptx válido.');
  const pres = parse(await presFile.async('text'));
  const presRels = parse(await zip.file('ppt/_rels/presentation.xml.rels').async('text'));
  const relTarget = {};
  Array.from(presRels.getElementsByTagNameNS(NS.rel, 'Relationship')).forEach((r) => { relTarget[r.getAttribute('Id')] = r.getAttribute('Target'); });
  const slidePaths = P(pres, 'sldId').map((s) => resolveTarget('ppt', relTarget[s.getAttributeNS(NS.r, 'id')]));
  if (!slidePaths.length) throw new Error('La plantilla no tiene diapositivas.');

  const slides = [];
  for (const path of slidePaths) {
    const xml = await zip.file(path).async('text');
    const relsPath = path.replace(/slides\/(slide\d+\.xml)$/, 'slides/_rels/$1.rels');
    const relsXml = zip.file(relsPath) ? await zip.file(relsPath).async('text') : null;
    slides.push({ path, xml, relsXml });
  }

  let cover = slides.find((s) => normTxt(s.xml).includes('NOMBRE DE LA CAMPA')) || slides[0];
  const bases = {};
  const mapa = {
    'VIDEOWALL': 'videowall', 'MEGAMUPI DIGITAL': 'megamupi', 'BANNER DIGITAL': 'banner',
    'ESPECTACULAR IN-STORE': 'instore', 'ESPECTACULAR OUT-STORE': 'outstore',
  };
  for (const s of slides) {
    if (s === cover) continue;
    const doc = parse(s.xml);
    const sps = P(doc, 'sp');
    const tienda = sps.find((sp) => normTxt(shapeText(sp)) === 'TIENDA NO.');
    if (!tienda) continue;
    const hermanos = Array.from(tienda.parentNode.childNodes).filter((n) => n.nodeType === 1 && n !== tienda && n.localName === 'sp' && shapeText(n));
    const sub = hermanos[0];
    if (!sub) continue;
    const key = mapa[normTxt(shapeText(sub)).replace(/\s*-\s*/g, '-')];
    if (key && !bases[key]) bases[key] = s;
  }
  const faltan = Object.keys(CATEGORIAS).filter((k) => !bases[k]);
  return { zip, cover, bases, faltan };
}

function imagenEnArea(w, h) {
  const r = Math.min(AREA.w / w, AREA.h / h);
  const cw = w * r, ch = h * r;
  return {
    x: Math.round((AREA.x + (AREA.w - cw) / 2) * EMU),
    y: Math.round((AREA.y + (AREA.h - ch) / 2) * EMU),
    cx: Math.round(cw * EMU),
    cy: Math.round(ch * EMU),
  };
}

function relsSinNotas(relsXml) {
  const doc = parse(relsXml);
  Array.from(doc.getElementsByTagNameNS(NS.rel, 'Relationship')).forEach((r) => {
    if (r.getAttribute('Type') === T_NOTES) r.parentNode.removeChild(r);
  });
  return doc;
}

function nextRid(relsDoc) {
  let max = 0;
  Array.from(relsDoc.getElementsByTagNameNS(NS.rel, 'Relationship')).forEach((r) => {
    const m = /(\d+)$/.exec(r.getAttribute('Id') || ''); if (m) max = Math.max(max, Number(m[1]));
  });
  return 'rId' + (max + 1);
}

/**
 * campana: { nombre, inicio, fin }
 * diapositivas: [{ categoria, nombreTienda, tienda, foto: { blob(JPEG), w, h } | null }]
 */
export async function generarPpt(buffer, campana, diapositivas, onProgress = () => {}) {
  const tpl = await analizarPlantilla(buffer);
  const zip = tpl.zip;

  // --- 1. Quitar diapositivas, notas e historial de cambios de la plantilla ---
  const presPath = 'ppt/presentation.xml';
  const presRelsPath = 'ppt/_rels/presentation.xml.rels';
  const pres = parse(await zip.file(presPath).async('text'));
  const presRels = parse(await zip.file(presRelsPath).async('text'));
  const quitarTipos = [T_SLIDE, 'http://schemas.microsoft.com/office/2016/11/relationships/changesInfo', 'http://schemas.microsoft.com/office/2015/10/relationships/revisionInfo'];
  Array.from(presRels.getElementsByTagNameNS(NS.rel, 'Relationship')).forEach((r) => {
    if (quitarTipos.includes(r.getAttribute('Type'))) {
      if (r.getAttribute('Type') !== T_SLIDE) zip.remove(resolveTarget('ppt', r.getAttribute('Target')));
      r.parentNode.removeChild(r);
    }
  });
  const sldIdLst = P(pres, 'sldIdLst')[0];
  P(sldIdLst, 'sldId').forEach((n) => sldIdLst.removeChild(n));
  // Las secciones (p14:sectionLst) y presentaciones personalizadas apuntan a las diapositivas viejas.
  Array.from(pres.getElementsByTagName('*')).filter((el) => el.localName === 'sectionLst').forEach((el) => {
    const ext = el.parentNode;
    if (ext && ext.localName === 'ext') ext.parentNode.removeChild(ext); else el.parentNode.removeChild(el);
  });
  P(pres, 'custShowLst').forEach((el) => el.parentNode.removeChild(el));
  Object.keys(zip.files).forEach((name) => {
    if (/^ppt\/(slides|notesSlides)\//.test(name) || /^ppt\/changesInfos\//.test(name)) zip.remove(name);
  });
  // docProps/app.xml enumera las diapositivas viejas; es opcional, se quita.
  const rootRelsPath = '_rels/.rels';
  const rootRels = parse(await zip.file(rootRelsPath).async('text'));
  Array.from(rootRels.getElementsByTagNameNS(NS.rel, 'Relationship')).forEach((r) => {
    if (/extended-properties$/.test(r.getAttribute('Type'))) { zip.remove(resolveTarget('', r.getAttribute('Target'))); r.parentNode.removeChild(r); }
  });
  zip.file(rootRelsPath, serialize(rootRels));

  const ct = parse(await zip.file('[Content_Types].xml').async('text'));
  Array.from(ct.getElementsByTagNameNS(NS.ct, 'Override')).forEach((o) => {
    const part = o.getAttribute('PartName');
    if (/^\/ppt\/(slides|notesSlides|changesInfos)\//.test(part) || /revisionInfo/.test(part) || part === '/docProps/app.xml') o.parentNode.removeChild(o);
  });
  const defaults = Array.from(ct.getElementsByTagNameNS(NS.ct, 'Default')).map((d) => d.getAttribute('Extension').toLowerCase());
  if (!defaults.includes('jpg')) {
    const d = ct.createElementNS(NS.ct, 'Default'); d.setAttribute('Extension', 'jpg'); d.setAttribute('ContentType', 'image/jpeg');
    ct.documentElement.insertBefore(d, ct.documentElement.firstChild);
  }

  // --- 2. Construir diapositivas nuevas ---
  const nuevas = [];
  // Portada
  {
    const doc = parse(tpl.cover.xml);
    const vigencia = fechaLarga(campana.inicio) + ' al ' + fechaLarga(campana.fin);
    P(doc, 'sp').forEach((sp) => {
      A(sp, 't').forEach((t) => {
        const v = normTxt(t.textContent);
        if (v.startsWith('NOMBRE DE LA CAMPA')) {
          setRunText(t, campana.nombre);
          const rPr = A(t.parentNode, 'rPr')[0];
          const base = Number(rPr && rPr.getAttribute('sz')) || 5400;
          if (rPr) rPr.setAttribute('sz', String(fitSize(campana.nombre, boxWidth(sp), base, 2400)));
        } else if (v === 'FECHA') {
          setRunText(t, vigencia);
        }
      });
    });
    nuevas.push({ xml: serialize(doc), relsDoc: relsSinNotas(tpl.cover.relsXml) });
  }

  let k = 0;
  for (const d of diapositivas) {
    k++;
    onProgress(k, diapositivas.length);
    const base = tpl.bases[d.categoria] || tpl.bases.videowall;
    const doc = parse(base.xml);
    const relsDoc = relsSinNotas(base.relsXml);
    const sps = P(doc, 'sp');
    const campSp = sps.find((sp) => normTxt(shapeText(sp)) === 'CAMPANA');
    if (campSp) {
      // Una línea si cabe a 18 pt o más; si no, dos líneas a 13 pt (deja libre la rayita de abajo).
      const uno = fitSize(campana.nombre, boxWidth(campSp), 3000, 1000);
      setShapeLines(campSp, [{ text: campana.nombre, sz: uno >= 1800 ? uno : 1300 }]);
    }
    const tiendaSp = sps.find((sp) => normTxt(shapeText(sp)) === 'TIENDA NO.');
    if (tiendaSp) {
      const sub = Array.from(tiendaSp.parentNode.childNodes).find((n) => n.nodeType === 1 && n !== tiendaSp && n.localName === 'sp' && shapeText(n));
      setShapeLines(tiendaSp, [{ text: d.nombreTienda, sz: fitSize(d.nombreTienda, boxWidth(tiendaSp), 4200, 2000) }]);
      if (sub) setShapeLines(sub, [{ text: 'Tienda ' + d.tienda, bold: false }, { text: CATEGORIAS[d.categoria] || '', bold: true }]);
    }
    const spTree = P(doc, 'spTree')[0];
    const id0 = maxShapeId(doc) + 1;
    if (d.foto) {
      const rid = nextRid(relsDoc);
      const media = 'evidencia_' + k + '.jpg';
      zip.file('ppt/media/' + media, d.foto.blob);
      const rel = relsDoc.createElementNS(NS.rel, 'Relationship');
      rel.setAttribute('Id', rid); rel.setAttribute('Type', T_IMAGE); rel.setAttribute('Target', '../media/' + media);
      relsDoc.documentElement.appendChild(rel);
      const g = imagenEnArea(d.foto.w, d.foto.h);
      appendXml(spTree,
        '<p:pic><p:nvPicPr><p:cNvPr id="' + id0 + '" name="Evidencia"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
        '<p:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
        '<p:spPr><a:xfrm><a:off x="' + g.x + '" y="' + g.y + '"/><a:ext cx="' + g.cx + '" cy="' + g.cy + '"/></a:xfrm>' + PIC_STYLE + '</p:spPr></p:pic>');
    } else {
      placeholderXml(id0).forEach((x) => appendXml(spTree, x));
    }
    nuevas.push({ xml: serialize(doc), relsDoc });
  }

  // --- 3. Registrar diapositivas en el paquete ---
  nuevas.forEach((s, i) => {
    const n = i + 1;
    zip.file('ppt/slides/slide' + n + '.xml', s.xml);
    zip.file('ppt/slides/_rels/slide' + n + '.xml.rels', serialize(s.relsDoc));
    const rid = 'rIdSlide' + n;
    const rel = presRels.createElementNS(NS.rel, 'Relationship');
    rel.setAttribute('Id', rid); rel.setAttribute('Type', T_SLIDE); rel.setAttribute('Target', 'slides/slide' + n + '.xml');
    presRels.documentElement.appendChild(rel);
    const sid = pres.createElementNS(NS.p, 'p:sldId');
    sid.setAttribute('id', String(1000 + n));
    sid.setAttributeNS(NS.r, 'r:id', rid);
    sldIdLst.appendChild(sid);
    const o = ct.createElementNS(NS.ct, 'Override');
    o.setAttribute('PartName', '/ppt/slides/slide' + n + '.xml'); o.setAttribute('ContentType', CT_SLIDE);
    ct.documentElement.appendChild(o);
  });
  zip.file(presPath, serialize(pres));
  zip.file(presRelsPath, serialize(presRels));
  zip.file('[Content_Types].xml', serialize(ct));

  // --- 4. Quitar imágenes de la plantilla que ya nadie usa (fotos de ejemplo) ---
  const usados = new Set();
  for (const name of Object.keys(zip.files)) {
    if (!name.endsWith('.rels') || zip.files[name].dir) continue;
    const dir = name.replace(/_rels\/[^/]+\.rels$/, '').replace(/\/$/, '');
    const doc = parse(await zip.file(name).async('text'));
    Array.from(doc.getElementsByTagNameNS(NS.rel, 'Relationship')).forEach((r) => {
      if (r.getAttribute('TargetMode') === 'External') return;
      usados.add(resolveTarget(dir, r.getAttribute('Target')));
    });
  }
  Object.keys(zip.files).forEach((name) => {
    if (name.startsWith('ppt/media/') && !zip.files[name].dir && !usados.has(name)) zip.remove(name);
  });

  return zip.generateAsync({
    type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 },
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  });
}

/** Corrige la orientación (EXIF) y reduce la foto a JPEG para la presentación. */
export async function prepararFoto(blob, maxLado = 2000) {
  const bmp = await createImageBitmap(blob, { imageOrientation: 'from-image' });
  const escala = Math.min(1, maxLado / Math.max(bmp.width, bmp.height));
  const w = Math.round(bmp.width * escala), h = Math.round(bmp.height * escala);
  const canvas = document.createElement('canvas');
  canvas.width = w; canvas.height = h;
  canvas.getContext('2d').drawImage(bmp, 0, 0, w, h);
  if (bmp.close) bmp.close();
  const jpeg = await new Promise((res, rej) => canvas.toBlob((b) => (b ? res(b) : rej(new Error('No pude procesar una foto.'))), 'image/jpeg', 0.86));
  return { blob: jpeg, w, h };
}

export function nombreArchivo(campana) {
  const limpio = (s) => String(s).replace(/[\\/:*?"<>|]/g, '').trim().replace(/\s+/g, '_');
  const f = (iso) => { const [y, m, d] = iso.split('-'); return d + '-' + m + '-' + y; };
  return 'Evidencias_' + limpio(campana.nombre) + '_' + f(campana.inicio) + '_al_' + f(campana.fin) + '.pptx';
}
