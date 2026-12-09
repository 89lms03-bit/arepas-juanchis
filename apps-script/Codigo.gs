/**
 * LAS AREPAS DE JUANCHIS — Recepción de pedidos en Google Sheets
 * ---------------------------------------------------------------
 * 1. Pega este código en Extensiones > Apps Script de una hoja de Google en blanco.
 * 2. Ejecuta la función "configurar" una sola vez (crea las pestañas, fórmulas y formatos).
 * 3. Implementar > Nueva implementación > Aplicación web
 *      - Ejecutar como: Yo
 *      - Quién tiene acceso: Cualquier persona
 * 4. Copia la URL que termina en /exec y pégala en index.html (CONFIG.sheetsUrl).
 */

const HOJAS = {
  pedidos: 'Pedidos',
  params: 'Parámetros',
  gastos: 'Gastos',
  semanal: 'Resumen semanal',
  tablero: 'Tablero'
};
const ZONA = 'America/Bogota';
// ID de la hoja (está en su URL). Así el código funciona dentro o fuera de la hoja.
const SHEET_ID = '1-16Btkejj37FsEV776MnGsxRQM1XhAzCwhTBtSvG7CI';
function libro_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive(); }
const NOTIFICAR_POR_CORREO = true; // te llega un correo por cada pedido nuevo

const COLS = ['ID', 'Fecha pedido', 'Viernes de entrega', 'Nombre', 'Celular', 'Entrega', 'Dirección / apto',
  'Forma de pago', 'Bowls', 'Chorizos', 'Valor bowls', 'Valor chorizos', 'Total venta',
  'Costo bowls', 'Costo chorizos', 'Costo total', 'Ganancia', 'Estado', 'Pagado', 'Notas', 'Fuera de horario'];

// ======================= CONFIGURACIÓN INICIAL =======================
function configurar() {
  const ss = libro_();
  // Si la hoja ya viene armada (como la que se creó en tu Drive), no toca nada
  if (ss.getSheetByName(HOJAS.tablero)) { Logger.log('La hoja ya está configurada.'); return; }
  ss.setSpreadsheetTimeZone(ZONA);
  ss.rename('Las arepas de Juanchis - Pedidos y ventas');

  // --- Parámetros ---
  const p = hoja_(ss, HOJAS.params);
  p.clear();
  p.getRange('A1:C1').setValues([['Parámetro', 'Valor', 'Notas']]);
  p.getRange('A2:C7').setValues([
    ['Precio bowl (5 arepas)', 11000, 'Precio de venta'],
    ['Precio chorizo', 3500, 'Precio de venta'],
    ['Costo por bowl', 0, 'LLENAR: lo que te cuesta hacer 1 bowl (peto, queso, empaque, gas...)'],
    ['Costo por chorizo', 0, 'LLENAR: lo que te cuesta 1 chorizo'],
    ['Arepas por bowl', 5, ''],
    ['Meta de ventas semanal', 0, 'Opcional']
  ]);
  p.getRange('B2:B7').setNumberFormat('$#,##0');
  p.getRange('B6').setNumberFormat('0');
  p.getRange('B4:B5').setBackground('#FFF3C4');
  estiloEncabezado_(p.getRange('A1:C1'));
  p.setColumnWidths(1, 1, 220); p.setColumnWidth(2, 120); p.setColumnWidth(3, 460);

  // --- Pedidos ---
  const ped = hoja_(ss, HOJAS.pedidos);
  if (ped.getLastRow() < 2) {
    ped.clear();
    ped.getRange(1, 1, 1, COLS.length).setValues([COLS]);
  }
  estiloEncabezado_(ped.getRange(1, 1, 1, COLS.length));
  ped.setFrozenRows(1);
  ped.getRange('B:B').setNumberFormat('dd/mm/yyyy hh:mm');
  ped.getRange('C:C').setNumberFormat('ddd dd/mm/yyyy');
  ped.getRange('K:Q').setNumberFormat('$#,##0');
  ped.getRange('R2:R').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Nuevo', 'Confirmado', 'Entregado', 'Cancelado'], true).build());
  const reglas = [
    ['Entregado', '#D9F2E3'], ['Cancelado', '#F4D3CF'], ['Confirmado', '#DCE8F7']
  ].map(([t, c]) => SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=$R2="${t}"`).setBackground(c).setRanges([ped.getRange('A2:U')]).build());
  ped.setConditionalFormatRules(reglas);
  ped.setColumnWidth(4, 160); ped.setColumnWidth(6, 230); ped.setColumnWidth(7, 180); ped.setColumnWidth(20, 220);

  // --- Gastos ---
  const g = hoja_(ss, HOJAS.gastos);
  if (g.getLastRow() < 1) g.getRange('A1:E1').setValues([['Fecha', 'Concepto', 'Categoría', 'Valor', 'Notas']]);
  estiloEncabezado_(g.getRange('A1:E1'));
  g.setFrozenRows(1);
  g.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
  g.getRange('D2:D').setNumberFormat('$#,##0');
  g.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Insumos', 'Empaques', 'Transporte', 'Publicidad', 'Equipos', 'Otro'], true).build());
  g.setColumnWidth(2, 260); g.setColumnWidth(5, 260);

  // --- Resumen semanal ---
  const s = hoja_(ss, HOJAS.semanal);
  s.clear();
  s.getRange('A1').setFormula(
    `=IFERROR(QUERY(Pedidos!A2:U, "select C, count(A), sum(I), sum(I)*${'5'}, sum(J), sum(M), sum(P), sum(Q) ` +
    `where C is not null and R <> 'Cancelado' group by C order by C desc ` +
    `label C 'Viernes', count(A) 'Pedidos', sum(I) 'Bowls', sum(I)*5 'Arepas a preparar', sum(J) 'Chorizos', ` +
    `sum(M) 'Ventas', sum(P) 'Costo producto', sum(Q) 'Ganancia bruta'", 0), "Aún no hay pedidos")`);
  estiloEncabezado_(s.getRange('A1:H1'));
  s.getRange('A2:A').setNumberFormat('ddd dd/mm/yyyy');
  s.getRange('F2:H').setNumberFormat('$#,##0');
  s.setFrozenRows(1);
  s.setColumnWidths(1, 8, 140);

  // --- Tablero ---
  const t = hoja_(ss, HOJAS.tablero);
  t.clear();
  t.getRange('A1').setValue('Las arepas de Juanchis — Tablero').setFontSize(18).setFontWeight('bold').setFontColor('#09366B');
  const filas = [
    ['VENTAS (todo el tiempo)', ''],
    ['Pedidos', '=COUNTIFS(Pedidos!A2:A,"<>",Pedidos!R2:R,"<>Cancelado")'],
    ['Ventas', '=SUMIFS(Pedidos!M2:M,Pedidos!R2:R,"<>Cancelado")'],
    ['Costo de producto', '=SUMIFS(Pedidos!P2:P,Pedidos!R2:R,"<>Cancelado")'],
    ['Otros gastos (pestaña Gastos)', '=SUM(Gastos!D2:D)'],
    ['GANANCIA NETA', '=B5-B6-B7'],
    ['Margen neto', '=IFERROR(B8/B5,0)'],
    ['Ticket promedio', '=IFERROR(B5/B4,0)'],
    ['Por cobrar (no pagado)', '=SUMIFS(Pedidos!M2:M,Pedidos!S2:S,FALSE,Pedidos!R2:R,"<>Cancelado",Pedidos!A2:A,"<>")'],
    ['', ''],
    ['PRÓXIMO VIERNES', '=TODAY()+MOD(5-WEEKDAY(TODAY(),2),7)'],
    ['Pedidos', '=COUNTIFS(Pedidos!C2:C,B13,Pedidos!R2:R,"<>Cancelado")'],
    ['Bowls', '=SUMIFS(Pedidos!I2:I,Pedidos!C2:C,B13,Pedidos!R2:R,"<>Cancelado")'],
    ['Arepas a preparar', "=B15*'Parámetros'!B6"],
    ['Chorizos', '=SUMIFS(Pedidos!J2:J,Pedidos!C2:C,B13,Pedidos!R2:R,"<>Cancelado")'],
    ['Ventas de ese viernes', '=SUMIFS(Pedidos!M2:M,Pedidos!C2:C,B13,Pedidos!R2:R,"<>Cancelado")'],
    ['Pedidos sin confirmar', '=COUNTIFS(Pedidos!C2:C,B13,Pedidos!R2:R,"Nuevo")']
  ];
  t.getRange(3, 1, filas.length, 2).setValues(filas.map(f => [f[0], '']));
  filas.forEach((f, i) => { if (f[1]) t.getRange(3 + i, 2).setFormula(f[1]); });
  t.getRange('B5:B8').setNumberFormat('$#,##0');
  t.getRange('B10:B11').setNumberFormat('$#,##0');
  t.getRange('B18').setNumberFormat('$#,##0');
  t.getRange('B9').setNumberFormat('0.0%');
  t.getRange('B13').setNumberFormat('dddd dd "de" mmmm');
  [3, 13].forEach(r => t.getRange(r, 1, 1, 2).setBackground('#09366B').setFontColor('#FFC753').setFontWeight('bold'));
  t.getRange('A8:B8').setFontWeight('bold').setBackground('#FFF3C4');
  t.setColumnWidth(1, 260); t.setColumnWidth(2, 200);

  // Orden de pestañas
  [HOJAS.tablero, HOJAS.pedidos, HOJAS.semanal, HOJAS.gastos, HOJAS.params].forEach((n, i) => {
    ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1);
  });
  const sobra = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (sobra && ss.getSheets().length > 5) ss.deleteSheet(sobra);
  ss.setActiveSheet(ss.getSheetByName(HOJAS.tablero));
  SpreadsheetApp.flush();
}

// ======================= RECEPCIÓN DE PEDIDOS =======================
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.web) return salida_({ ok: false }); // campo trampa anti-spam
    const id = txt_(d.id, 20);
    const nombre = txt_(d.nombre, 80);
    const bowls = ent_(d.bowls), chorizos = ent_(d.chorizos);
    if (!id || !nombre || (bowls + chorizos) === 0) return salida_({ ok: false, error: 'datos incompletos' });

    const ss = libro_();
    if (ss.getSpreadsheetTimeZone() !== ZONA) ss.setSpreadsheetTimeZone(ZONA);
    const ped = ss.getSheetByName(HOJAS.pedidos);
    // Evita duplicados si el cliente toca el botón dos veces
    if (ped.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext()) return salida_({ ok: true, dup: true });

    const p = ss.getSheetByName(HOJAS.params).getRange('B2:B5').getValues().map(r => Number(r[0]) || 0);
    const [precioBowl, precioChorizo, costoBowl, costoChorizo] = p;
    const ahora = new Date();
    const entrega = viernesDeEntrega_(ahora);

    const vB = bowls * precioBowl, vC = chorizos * precioChorizo;
    const cB = bowls * costoBowl, cC = chorizos * costoChorizo;
    ped.appendRow([
      id, ahora, entrega.fecha, nombre, "'" + txt_(d.celular, 20), txt_(d.entrega, 80), txt_(d.direccion, 120),
      txt_(d.pago, 30), bowls, chorizos, vB, vC, vB + vC, cB, cC, cB + cC, (vB + vC) - (cB + cC),
      'Nuevo', false, txt_(d.notas, 300), entrega.fueraDeHorario ? 'Sí' : ''
    ]);
    const fila = ped.getLastRow();
    ped.getRange(fila, 19).insertCheckboxes();

    if (NOTIFICAR_POR_CORREO) {
      try {
        MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
          `Nuevo pedido ${id} · ${nombre} · $${(vB + vC).toLocaleString('es-CO')}`,
          `${bowls} bowl(s), ${chorizos} chorizo(s)\nEntrega: ${d.entrega} ${d.direccion || ''}\nCelular: ${d.celular}\nPago: ${d.pago}\nNotas: ${d.notas || '-'}\n\nHoja: ${ss.getUrl()}`);
      } catch (err) { /* si falla el correo, el pedido igual queda guardado */ }
    }
    return salida_({ ok: true, id: id });
  } catch (err) {
    return salida_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return salida_({ ok: true, mensaje: 'Servicio de pedidos de Las arepas de Juanchis activo' });
}

// ======================= AUXILIARES =======================
function viernesDeEntrega_(ahora) {
  const dow = Number(Utilities.formatDate(ahora, ZONA, 'u')); // 1=lunes ... 7=domingo
  const hora = Number(Utilities.formatDate(ahora, ZONA, 'H'));
  const abierto = (dow >= 1 && dow <= 3) || (dow === 4 && hora < 12);
  let dias = (5 - dow + 7) % 7;
  if (!abierto && (dow === 4 || dow === 5)) dias += 7;
  if (dias === 0) dias = 7;
  const hoy = Utilities.formatDate(ahora, ZONA, 'yyyy-MM-dd').split('-').map(Number);
  // Fecha pura (medianoche en Bogotá) para que cuadre con HOY() en la hoja
  const destino = Utilities.formatDate(new Date(Date.UTC(hoy[0], hoy[1] - 1, hoy[2] + dias, 12)), 'UTC', 'yyyy-MM-dd');
  return { fecha: Utilities.parseDate(destino, ZONA, 'yyyy-MM-dd'), fueraDeHorario: !abierto };
}
function hoja_(ss, nombre) { return ss.getSheetByName(nombre) || ss.insertSheet(nombre); }
function estiloEncabezado_(r) { r.setBackground('#09366B').setFontColor('#FFFFFF').setFontWeight('bold'); }
function txt_(v, max) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, max).trim(); }
function ent_(v) { const n = Math.floor(Number(v)); return isFinite(n) && n > 0 && n < 100 ? n : 0; }
function salida_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
