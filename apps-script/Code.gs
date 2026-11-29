/**
 * Refuerzapp · Servidor en Google Apps Script
 * Guarda los datos en esta hoja de cálculo y genera los documentos en Google Docs.
 *
 * 1) Cambia la CLAVE de abajo por una tuya (la misma que pondrás en la app).
 * 2) Implementar → Nueva implementación → Aplicación web
 *    · Ejecutar como: Yo   · Quién tiene acceso: Cualquier usuario
 * 3) Copia la URL que termina en /exec y pégala en la app (Ajustes → Conexión con Google).
 * 4) Opcional: ejecuta una vez la función instalarResumenAutomatico() para que cada día
 *    lectivo a las 15:00 se cree solo el resumen diario.
 */
const CLAVE = 'cambia-esta-clave';
const COLECCIONES = ['ajustes','trimestres','grupos','alumnos','horario','sesiones','pendientes','documentos'];
const FRANJAS = [
  {ini:'09:00', fin:'10:00', min:60},
  {ini:'10:00', fin:'11:00', min:60},
  {ini:'11:00', fin:'12:00', min:60},
  {ini:'12:30', fin:'13:15', min:45},
  {ini:'13:15', fin:'14:00', min:45},
];
const TIPOS = {refuerzo:'Refuerzo', sustitucion:'Sustitución', cotutoria:'Cotutoría'};
const MODALIDADES = {individual:'Individual', grupo:'Grupo', flexible:'Agrupamiento flexible'};
const PART = {alta:'Participa activamente', media:'Participación media', baja:'Poca participación'};
const CARPETA = 'Refuerzapp';
const TZ = 'Europe/Madrid';

/* ======================= Entrada web ======================= */
function doGet(){
  return ContentService.createTextOutput('Refuerzapp está funcionando.');
}
function doPost(e){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(20000);
    const p = JSON.parse(e.postData.contents);
    if (p.clave !== CLAVE) return salida({ok:false, error:'Clave incorrecta'});
    switch (p.accion){
      case 'ping': return salida({ok:true});
      case 'sync': return salida({ok:true, datos: sync(p.cambios || {})});
      case 'resumenDiario': return salida(Object.assign({ok:true}, resumenDiario(p.fecha)));
      case 'informeTrimestral': return salida(Object.assign({ok:true}, informeTrimestral(p.trimestreId)));
      default: return salida({ok:false, error:'Acción desconocida'});
    }
  }catch(err){
    return salida({ok:false, error: String(err && err.message || err)});
  }finally{
    try{ lock.releaseLock(); }catch(_){}
  }
}
function salida(o){
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ======================= Datos ======================= */
const CABECERA = ['id','actualizado','borrado','datos','resumen legible'];
function hoja(nombre){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName(nombre);
  if (!h){
    h = ss.insertSheet(nombre);
    h.getRange(1,1,1,CABECERA.length).setValues([CABECERA]).setFontWeight('bold').setBackground('#E3F5F2');
    h.setFrozenRows(1);
    h.setColumnWidth(4, 120); h.setColumnWidth(5, 520);
  }
  return h;
}
function leer(col){
  const h = hoja(col);
  const n = h.getLastRow() - 1;
  const mapa = {};
  if (n <= 0) return {mapa, filas:{}};
  const v = h.getRange(2,1,n,4).getValues();
  const filas = {};
  v.forEach((r, i) => {
    if (!r[0]) return;
    try{ mapa[r[0]] = JSON.parse(r[3]); filas[r[0]] = i + 2; }catch(_){}
  });
  return {mapa, filas};
}
function sync(cambios){
  const salidaDatos = {};
  COLECCIONES.forEach(col => {
    const {mapa, filas} = leer(col);
    const h = hoja(col);
    (cambios[col] || []).forEach(r => {
      const prev = mapa[r.id];
      if (prev && (prev.act || 0) > (r.act || 0)) return; // la del servidor es más reciente
      mapa[r.id] = r;
      const fila = [r.id, new Date(r.act || Date.now()), r.borrado ? 'sí' : '', JSON.stringify(r), legible(col, r)];
      if (filas[r.id]) h.getRange(filas[r.id], 1, 1, fila.length).setValues([fila]);
      else { h.appendRow(fila); filas[r.id] = h.getLastRow(); }
    });
    salidaDatos[col] = Object.keys(mapa).map(k => mapa[k]);
  });
  return salidaDatos;
}
function todo(){
  const d = {};
  COLECCIONES.forEach(col => {
    const m = leer(col).mapa;
    d[col] = {};
    Object.keys(m).forEach(k => { if (!m[k].borrado) d[col][k] = m[k]; });
  });
  return d;
}
function legible(col, r){
  try{
    if (col === 'sesiones'){
      const f = FRANJAS[r.franja] || {};
      const n = Object.keys(r.alumnos || {}).filter(k => r.alumnos[k].presente).length;
      return [r.fecha, f.ini + '-' + f.fin, TIPOS[r.tipo], r.tipo !== 'sustitucion' ? MODALIDADES[r.modalidad] : ('sustituye a ' + (r.sustituye || '—')), n + ' alumnos', (r.trabajo || []).map(t => t.texto + (t.estado === 'pendiente' ? ' (pendiente)' : '')).join('; '), r.observaciones || ''].join(' · ');
    }
    if (col === 'pendientes') return r.texto + ' · ' + r.estado + ' · desde ' + r.creado + (r.cerrado ? ' · cerrado ' + r.cerrado : '');
    if (col === 'alumnos' || col === 'grupos') return r.nombre;
    if (col === 'trimestres') return r.nombre + ' · ' + r.inicio + ' a ' + r.fin;
    if (col === 'documentos') return r.nombre + ' · ' + r.url;
  }catch(_){}
  return '';
}

/* ======================= Utilidades de documentos ======================= */
function carpeta(sub){
  const raiz = buscarCarpeta(DriveApp.getRootFolder(), CARPETA);
  return sub ? buscarCarpeta(raiz, sub) : raiz;
}
function buscarCarpeta(padre, nombre){
  const it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}
function documento(sub, nombre){
  const c = carpeta(sub);
  const it = c.getFilesByName(nombre);
  let doc;
  if (it.hasNext()){
    doc = DocumentApp.openById(it.next().getId());
    doc.getBody().clear();
  } else {
    doc = DocumentApp.create(nombre);
    const f = DriveApp.getFileById(doc.getId());
    c.addFile(f); DriveApp.getRootFolder().removeFile(f);
  }
  const b = doc.getBody();
  b.setMarginTop(56).setMarginBottom(56).setMarginLeft(62).setMarginRight(62);
  const estilo = {};
  estilo[DocumentApp.Attribute.FONT_FAMILY] = 'Arial';
  estilo[DocumentApp.Attribute.FONT_SIZE] = 11;
  b.setAttributes(estilo);
  return doc;
}
function deISO(s){ const p = s.split('-').map(Number); return new Date(p[0], p[1]-1, p[2]); }
function fechaLarga(s){
  const d = deISO(s);
  const dias = ['domingo','lunes','martes','miércoles','jueves','viernes','sábado'];
  const meses = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  return dias[d.getDay()] + ', ' + d.getDate() + ' de ' + meses[d.getMonth()] + ' de ' + d.getFullYear();
}
function fechaCorta(s){ const p = s.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function nombreAl(d, id){ return d.alumnos[id] ? d.alumnos[id].nombre : '(alumno/a eliminado)'; }
/* Servidor: nombre y apellidos: se muestran «Nombre Apellidos» y se ordenan por apellidos */
const PARTICULAS = new Set(['de','del','la','las','los','y','san','santa','da','das','do','dos','van','von','di']);
function partirNombre(completo){
  const w = String(completo || '').trim().split(/\s+/).filter(Boolean);
  if (w.length < 2) return {pila: w.join(' '), apellidos: ''};
  const tomarApellido = fin => { let i = fin; while (i - 1 > 0 && PARTICULAS.has(w[i-1].toLowerCase())) i--; return i; };
  let ini = tomarApellido(w.length - 1);
  if (ini > 1) ini = tomarApellido(ini - 1);
  if (ini < 1) ini = 1;
  return {pila: w.slice(0, ini).join(' '), apellidos: w.slice(ini).join(' ')};
}
function pilaDe(a){ return a.pila != null ? a.pila : partirNombre(a.nombre).pila; }
function apellidosDe(a){ return a.apellidos != null ? a.apellidos : partirNombre(a.nombre).apellidos; }
function ordenAlumnos(a, b){
  const sin = s => s.replace(/^((de|del|la|las|los)\s+)+/i, '');
  return (sin(apellidosDe(a)) + ' ' + pilaDe(a)).localeCompare(sin(apellidosDe(b)) + ' ' + pilaDe(b), 'es', {sensitivity:'base'});
}
function nombreGr(d, id){ return d.grupos[id] ? d.grupos[id].nombre : '(grupo eliminado)'; }
function horas(min){ return String(Math.round(min / 6) / 10).replace('.', ','); }

function titulo(b, txt, sub){
  b.getParagraphs()[0].setText(txt).setHeading(DocumentApp.ParagraphHeading.TITLE);
  if (sub) b.appendParagraph(sub).setHeading(DocumentApp.ParagraphHeading.SUBTITLE);
}
function h1(b, t){ return b.appendParagraph(t).setHeading(DocumentApp.ParagraphHeading.HEADING1); }
function h2(b, t){ return b.appendParagraph(t).setHeading(DocumentApp.ParagraphHeading.HEADING2); }
function h3(b, t){ return b.appendParagraph(t).setHeading(DocumentApp.ParagraphHeading.HEADING3); }
function p(b, t){ return b.appendParagraph(t).setHeading(DocumentApp.ParagraphHeading.NORMAL); }
function etiqueta(b, et, valor){
  const par = p(b, et + ': ' + valor);
  par.editAsText().setBold(0, et.length, true);
  return par;
}
function vineta(b, t){ return b.appendListItem(t).setGlyphType(DocumentApp.GlyphType.BULLET); }
function tabla(b, filas){
  const t = b.appendTable(filas);
  t.setBorderColor('#C9D2DE');
  const cab = t.getRow(0);
  for (let i = 0; i < cab.getNumCells(); i++){
    cab.getCell(i).setBackgroundColor('#E3F5F2').editAsText().setBold(true);
  }
  for (let r = 0; r < t.getNumRows(); r++) for (let c = 0; c < t.getRow(r).getNumCells(); c++){
    t.getRow(r).getCell(c).setPaddingTop(3).setPaddingBottom(3);
  }
  return t;
}

/* ======================= Resumen diario ======================= */
function resumenDiario(fecha){
  if (!fecha) throw new Error('Falta la fecha');
  const d = todo();
  const aj = d.ajustes.general || {};
  const ses = Object.values(d.sesiones).filter(s => s.fecha === fecha).sort((a,b) => a.franja - b.franja);
  if (!ses.length) throw new Error('No hay sesiones registradas ese día');
  const nombre = 'Resumen diario ' + fecha + ' (' + fechaLarga(fecha).split(',')[0] + ')';
  const doc = documento('Resúmenes diarios', nombre);
  const b = doc.getBody();
  titulo(b, 'Resumen diario de apoyo educativo', fechaLarga(fecha).replace(/^./, c => c.toUpperCase()));
  if (aj.docente) etiqueta(b, 'Maestra', aj.docente);
  if (aj.centro) etiqueta(b, 'Centro', aj.centro);
  const min = {refuerzo:0, sustitucion:0, cotutoria:0};
  ses.forEach(s => min[s.tipo] += FRANJAS[s.franja].min);
  etiqueta(b, 'Dedicación', Object.keys(min).filter(k => min[k]).map(k => TIPOS[k] + ' ' + horas(min[k]) + ' h').join(' · '));

  ses.forEach(s => {
    const f = FRANJAS[s.franja];
    h2(b, f.ini + '–' + f.fin + ' · ' + nombreGr(d, s.grupoId) + ' · ' + TIPOS[s.tipo] + (s.tipo !== 'sustitucion' ? ' (' + MODALIDADES[s.modalidad] + ')' : ''));
    if (s.tipo === 'sustitucion' && s.sustituye) etiqueta(b, 'Sustituye a', s.sustituye);
    if (s.areas && s.areas.length) etiqueta(b, 'Áreas', s.areas.join(', '));
    const pres = Object.keys(s.alumnos || {}).filter(k => s.alumnos[k].presente);
    if (s.tipo !== 'sustitucion' && pres.length){
      const filas = [['Alumno/a','Participación','Observación']];
      pres.sort((x,y) => d.alumnos[x] && d.alumnos[y] ? ordenAlumnos(d.alumnos[x], d.alumnos[y]) : nombreAl(d,x).localeCompare(nombreAl(d,y),'es')).forEach(id => {
        const a = s.alumnos[id];
        filas.push([nombreAl(d, id), a.part ? PART[a.part] : '—', a.nota || '']);
      });
      tabla(b, filas);
    }
    const trab = s.trabajo || [];
    if (trab.length){
      h3(b, 'Trabajo de la sesión');
      trab.forEach(t => vineta(b, (t.estado === 'conseguido' ? '✓ ' : '⏳ ') + t.texto + (t.estado === 'pendiente' ? ' (pendiente)' : '')));
    }
    const rev = s.revisados || {};
    const ids = Object.keys(rev).filter(k => d.pendientes[k]);
    if (ids.length){
      h3(b, 'Pendientes revisados');
      ids.forEach(k => vineta(b, d.pendientes[k].texto + ': ' + ({conseguido:'conseguido', sigue:'sigue pendiente', descartado:'descartado'})[rev[k]]));
    }
    if (s.observaciones){ h3(b, 'Observaciones'); p(b, s.observaciones); }
  });

  // Pendientes abiertos al cierre del día
  const grupos = Array.from(new Set(ses.map(s => s.grupoId)));
  const abiertos = Object.values(d.pendientes).filter(x => grupos.indexOf(x.grupoId) >= 0 && x.creado <= fecha && (x.estado === 'abierto' || (x.cerrado && x.cerrado > fecha)));
  h1(b, 'Pendiente para próximas sesiones');
  if (!abiertos.length) p(b, 'No queda trabajo pendiente en los grupos atendidos hoy.');
  grupos.forEach(g => {
    const l = abiertos.filter(x => x.grupoId === g);
    if (!l.length) return;
    h3(b, nombreGr(d, g));
    l.forEach(x => vineta(b, x.texto + ' (desde el ' + fechaCorta(x.creado) + ')' + (x.alumnos && x.alumnos.length ? ' · ' + x.alumnos.map(i => nombreAl(d,i)).join(', ') : '')));
  });
  doc.saveAndClose();
  return {docId: doc.getId(), url: doc.getUrl(), nombre};
}

/* ======================= Informe trimestral ======================= */
function informeTrimestral(tid){
  const d = todo();
  const t = d.trimestres[tid];
  if (!t) throw new Error('Trimestre no encontrado');
  const aj = d.ajustes.general || {};
  const ses = Object.values(d.sesiones).filter(s => s.fecha >= t.inicio && s.fecha <= t.fin).sort((a,b) => (a.fecha + a.franja).localeCompare(b.fecha + b.franja));
  if (!ses.length) throw new Error('No hay sesiones en ese trimestre');
  const nombre = 'Informe trimestral · ' + t.nombre + ' ' + (t.curso || '');
  const doc = documento('Informes trimestrales', nombre.trim());
  const b = doc.getBody();
  titulo(b, 'Informe trimestral de apoyo educativo', t.nombre + (t.curso ? ' · Curso ' + t.curso : ''));
  if (aj.docente) etiqueta(b, 'Maestra', aj.docente);
  if (aj.centro) etiqueta(b, 'Centro', aj.centro);
  etiqueta(b, 'Periodo', fechaCorta(t.inicio) + ' – ' + fechaCorta(t.fin));

  // 1. Dedicación
  h1(b, '1. Dedicación horaria');
  const porTipo = {refuerzo:{n:0,m:0}, sustitucion:{n:0,m:0}, cotutoria:{n:0,m:0}};
  ses.forEach(s => { porTipo[s.tipo].n++; porTipo[s.tipo].m += FRANJAS[s.franja].min; });
  const totM = ses.reduce((m, s) => m + FRANJAS[s.franja].min, 0);
  const filasT = [['Tipo','Sesiones','Horas','% del tiempo']];
  Object.keys(porTipo).filter(k => k !== 'cotutoria' || porTipo[k].n).forEach(k => filasT.push([TIPOS[k], String(porTipo[k].n), horas(porTipo[k].m), totM ? Math.round(porTipo[k].m / totM * 100) + ' %' : '—']));
  filasT.push(['Total', String(ses.length), horas(totM), '100 %']);
  tabla(b, filasT);
  if (porTipo.sustitucion.m){
    p(b, 'Las sustituciones han ocupado ' + horas(porTipo.sustitucion.m) + ' h (' + Math.round(porTipo.sustitucion.m / totM * 100) + ' % del tiempo registrado), que no se han dedicado al apoyo previsto.');
  }

  // 2. Por grupo
  h1(b, '2. Apoyo por grupo');
  const grupos = Array.from(new Set(ses.filter(s => s.tipo !== 'sustitucion').map(s => s.grupoId))).sort((a,b) => nombreGr(d,a).localeCompare(nombreGr(d,b),'es'));
  const filasG = [['Grupo','Sesiones','Horas','Individual','Grupo','Agrup. flexible']];
  grupos.forEach(g => {
    const l = ses.filter(s => s.grupoId === g && s.tipo !== 'sustitucion');
    const c = k => String(l.filter(s => s.modalidad === k).length);
    filasG.push([nombreGr(d,g), String(l.length), horas(l.reduce((m,s) => m + FRANJAS[s.franja].min, 0)), c('individual'), c('grupo'), c('flexible')]);
  });
  if (grupos.length) tabla(b, filasG); else p(b, 'Sin sesiones de refuerzo ni cotutoría en este trimestre.');
  const areas = {};
  ses.forEach(s => (s.areas || []).forEach(a => areas[a] = (areas[a] || 0) + 1));
  if (Object.keys(areas).length){
    h3(b, 'Áreas trabajadas');
    Object.keys(areas).sort((a,b) => areas[b] - areas[a]).forEach(a => vineta(b, a + ': ' + areas[a] + ' sesiones'));
  }

  // 3. Seguimiento del alumnado
  h1(b, '3. Seguimiento individual del alumnado');
  grupos.forEach(g => {
    const als = Object.values(d.alumnos).filter(a => a.grupoId === g).sort(ordenAlumnos);
    const filas = [['Alumno/a','Sesiones','Activa','Media','Poca','Tendencia']];
    const notas = [];
    als.forEach(a => {
      const st = {n:0, alta:0, media:0, baja:0}; const seq = [];
      ses.forEach(s => { const x = s.alumnos && s.alumnos[a.id]; if (x && x.presente){ st.n++; if (x.part){ st[x.part]++; seq.push(x.part); } if (x.nota) notas.push([a.nombre, s.fecha, x.nota]); } });
      if (!st.n) return;
      filas.push([a.nombre, String(st.n), String(st.alta), String(st.media), String(st.baja), tendencia(seq)]);
    });
    if (filas.length === 1) return;
    h2(b, nombreGr(d, g));
    tabla(b, filas);
    if (notas.length){
      h3(b, 'Observaciones individuales');
      notas.forEach(n => vineta(b, n[0] + ' (' + fechaCorta(n[1]) + '): ' + n[2]));
    }
  });

  // 4. Logros
  h1(b, '4. Trabajo conseguido');
  const conseguidos = [];
  ses.forEach(s => (s.trabajo || []).forEach(x => { if (x.estado === 'conseguido') conseguidos.push([s.grupoId, s.fecha, x.texto]); }));
  Object.values(d.pendientes).forEach(x => { if (x.estado === 'conseguido' && x.cerrado >= t.inicio && x.cerrado <= t.fin) conseguidos.push([x.grupoId, x.cerrado, x.texto + ' (tras quedar pendiente el ' + fechaCorta(x.creado) + ')']); });
  if (!conseguidos.length) p(b, 'No se ha registrado trabajo conseguido.');
  Array.from(new Set(conseguidos.map(c => c[0]))).forEach(g => {
    h3(b, nombreGr(d, g));
    conseguidos.filter(c => c[0] === g).sort((x,y) => x[1].localeCompare(y[1])).forEach(c => vineta(b, fechaCorta(c[1]) + ' · ' + c[2]));
  });

  // 5. Pendiente
  h1(b, '5. Trabajo pendiente al cierre del trimestre');
  const pend = Object.values(d.pendientes).filter(x => x.creado <= t.fin && (x.estado === 'abierto' || (x.cerrado && x.cerrado > t.fin)));
  if (!pend.length) p(b, 'No queda trabajo pendiente.');
  Array.from(new Set(pend.map(x => x.grupoId))).forEach(g => {
    h3(b, nombreGr(d, g));
    pend.filter(x => x.grupoId === g).forEach(x => vineta(b, x.texto + ' (desde el ' + fechaCorta(x.creado) + ')' + (x.alumnos && x.alumnos.length ? ' · ' + x.alumnos.map(i => nombreAl(d,i)).join(', ') : '')));
  });

  // 6. Sustituciones
  const sus = ses.filter(s => s.tipo === 'sustitucion');
  h1(b, '6. Sustituciones realizadas');
  if (!sus.length) p(b, 'No se han realizado sustituciones.');
  else {
    const filas = [['Fecha','Franja','Grupo','Sustituye a']];
    sus.forEach(s => filas.push([fechaCorta(s.fecha), FRANJAS[s.franja].ini + '–' + FRANJAS[s.franja].fin, nombreGr(d, s.grupoId), s.sustituye || '—']));
    tabla(b, filas);
  }

  // 7. Observaciones de las sesiones
  const obs = ses.filter(s => s.observaciones);
  if (obs.length){
    h1(b, '7. Observaciones de las sesiones');
    obs.forEach(s => vineta(b, fechaCorta(s.fecha) + ' · ' + nombreGr(d, s.grupoId) + ': ' + s.observaciones));
  }

  // 8. Valoración
  h1(b, (obs.length ? '8' : '7') + '. Valoración y propuestas de mejora');
  p(b, 'Valoración general del trimestre:').editAsText().setBold(true);
  p(b, '');
  p(b, 'Propuestas para el próximo trimestre:').editAsText().setBold(true);
  p(b, '');

  doc.saveAndClose();
  return {docId: doc.getId(), url: doc.getUrl(), nombre: nombre.trim()};
}
function tendencia(seq){
  if (seq.length < 4) return '—';
  const v = {alta:3, media:2, baja:1};
  const mitad = Math.floor(seq.length / 2);
  const media = l => l.reduce((m, x) => m + v[x], 0) / l.length;
  const dif = media(seq.slice(mitad)) - media(seq.slice(0, mitad));
  return dif > 0.3 ? 'Mejora' : dif < -0.3 ? 'Empeora' : 'Estable';
}

/* ======================= Resumen automático ======================= */
function instalarResumenAutomatico(){
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'resumenAutomatico').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('resumenAutomatico').timeBased().everyDays(1).atHour(15).inTimezone(TZ).create();
}
function resumenAutomatico(){
  const hoy = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  try{
    const r = resumenDiario(hoy);
    const {mapa} = leer('documentos');
    const rec = {id: r.docId, nombre: r.nombre, url: r.url, act: Date.now()};
    if (!mapa[r.docId]) sync({documentos:[rec]});
  }catch(e){ /* sin sesiones hoy: no se crea nada */ }
}
