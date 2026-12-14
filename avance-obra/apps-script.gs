// TFZ · Avance de obra — servidor en Google Apps Script
// 1. Cambia los dos códigos de acceso de abajo (no los compartas en el repositorio).
//    Pégalo en un proyecto nuevo de script.google.com (no hace falta crear hojas de cálculo).
// 2. Implementar > Nueva implementación > Aplicación web
//    Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario
// 3. Copia la URL de la aplicación web y pégala en avance-obra/index.html (const API).

const PIN_TECNICO = 'CAMBIAR-TECNICO';
const PIN_ADMIN = 'CAMBIAR-ADMIN';
const CARPETA_FOTOS = 'TFZ Avance de obra - fotos';
const ZONA = 'America/Bogota';

const H_AV = ['Obra', 'Equipo', 'Paso', 'Actividad', 'Hecho por', 'Fecha'];
const H_NO = ['Id', 'Obra', 'Equipo', 'Nota', 'Fotos', 'Autor', 'Fecha'];
const H_PL = ['Obra', 'Equipo', 'Inicio', 'Fin'];

function doGet() {
  return out({ ok: true, app: 'TFZ avance de obra' });
}

function doPost(e) {
  let r;
  try {
    const q = JSON.parse(e.postData.contents);
    const rol = q.pin === PIN_ADMIN ? 'admin' : q.pin === PIN_TECNICO ? 'tecnico' : null;
    if (!rol) return out({ ok: false, error: 'Código de acceso incorrecto' });
    const obra = String(q.obra || '').slice(0, 60);
    if (!obra) throw new Error('Falta la obra');
    switch (q.action) {
      case 'login': r = {}; break;
      case 'estado': r = estado(obra); break;
      case 'marcar': r = conLock(() => marcar(obra, q)); break;
      case 'nota': r = nota(obra, q); break;
      case 'borrarNota': r = conLock(() => borrarNota(obra, q, rol)); break;
      case 'plan':
        if (rol !== 'admin') throw new Error('Solo el administrador cambia las fechas');
        r = conLock(() => plan(obra, q));
        break;
      default: throw new Error('Acción desconocida');
    }
    r.ok = true;
    r.rol = rol;
  } catch (err) {
    r = { ok: false, error: String((err && err.message) || err) };
  }
  return out(r);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function conLock(f) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return f(); } finally { l.releaseLock(); }
}

// El script crea solo su hoja de registro en tu Drive la primera vez (no tienes que crearla).
function libro() {
  const pr = PropertiesService.getScriptProperties();
  const id = pr.getProperty('LIBRO_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('TFZ Avance de obra - registro');
  pr.setProperty('LIBRO_ID', ss.getId());
  return ss;
}

function hoja(nombre, enc) {
  const ss = libro();
  let h = ss.getSheetByName(nombre);
  if (!h) {
    h = ss.insertSheet(nombre);
    h.appendRow(enc);
    h.setFrozenRows(1);
    h.getRange(1, 1, 1, enc.length).setFontWeight('bold');
  }
  return h;
}

function filas(h) {
  const v = h.getDataRange().getValues();
  v.shift();
  return v;
}

function fecha(d) {
  return d instanceof Date ? Utilities.formatDate(d, ZONA, 'yyyy-MM-dd') : String(d);
}

function nombre(q) {
  return String(q.nombre || '').trim().slice(0, 60) || 'Sin nombre';
}

function estado(obra) {
  const avance = filas(hoja('Avance', H_AV)).filter(f => f[0] === obra)
    .map(f => ({ eq: f[1], paso: Number(f[2]), por: f[4], ts: new Date(f[5]).getTime() }));
  const notas = filas(hoja('Notas', H_NO)).filter(f => f[1] === obra)
    .map(f => ({ id: f[0], eq: f[2], txt: f[3], fotos: String(f[4] || '').split(',').filter(String), por: f[5], ts: new Date(f[6]).getTime() }))
    .reverse();
  const planes = filas(hoja('Plan', H_PL)).filter(f => f[0] === obra)
    .map(f => ({ eq: f[1], ini: fecha(f[2]), fin: fecha(f[3]) }));
  return { avance: avance, notas: notas, plan: planes };
}

function marcar(obra, q) {
  const h = hoja('Avance', H_AV);
  const v = h.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (v[i][0] === obra && v[i][1] === q.eq && Number(v[i][2]) === Number(q.paso)) h.deleteRow(i + 1);
  }
  if (q.on) h.appendRow([obra, q.eq, Number(q.paso), String(q.actividad || ''), nombre(q), new Date()]);
  return estado(obra);
}

function carpeta() {
  const it = DriveApp.getFoldersByName(CARPETA_FOTOS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_FOTOS);
}

function nota(obra, q) {
  const ids = [];
  const fotos = (q.fotos || []).slice(0, 10);
  if (fotos.length) {
    const fol = carpeta();
    fotos.forEach((f, i) => {
      const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mime || 'image/jpeg',
        obra + '_' + q.eq + '_' + Date.now() + '_' + i + '.jpg');
      const file = fol.createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      ids.push(file.getId());
    });
  }
  return conLock(() => {
    hoja('Notas', H_NO).appendRow([Utilities.getUuid(), obra, q.eq, String(q.txt || '').slice(0, 2000), ids.join(','), nombre(q), new Date()]);
    return estado(obra);
  });
}

function borrarNota(obra, q, rol) {
  const h = hoja('Notas', H_NO);
  const v = h.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (v[i][0] === q.id && v[i][1] === obra) {
      if (rol !== 'admin' && v[i][5] !== nombre(q)) throw new Error('Solo quien la escribió puede borrarla');
      String(v[i][4] || '').split(',').filter(String).forEach(id => {
        try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
      });
      h.deleteRow(i + 1);
    }
  }
  return estado(obra);
}

function plan(obra, q) {
  const h = hoja('Plan', H_PL);
  const nuevos = (q.plan || []).filter(p => /^\d{4}-\d{2}-\d{2}$/.test(p.ini) && /^\d{4}-\d{2}-\d{2}$/.test(p.fin));
  const eqs = nuevos.map(p => p.eq);
  const v = h.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (v[i][0] === obra && eqs.indexOf(v[i][1]) >= 0) h.deleteRow(i + 1);
  }
  nuevos.forEach(p => h.appendRow([obra, p.eq, "'" + p.ini, "'" + p.fin]));
  return estado(obra);
}

// Ejecuta esta función una vez desde el editor para conceder permisos y crear las hojas.
function preparar() {
  hoja('Avance', H_AV);
  hoja('Notas', H_NO);
  hoja('Plan', H_PL);
  carpeta();
}
