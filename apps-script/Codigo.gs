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
// Días especiales de entrega (además de los viernes) y viernes sin entrega (vacaciones)
const FECHAS_ESPECIALES = ['2026-12-23'];
const VIERNES_CERRADOS = ['2026-12-25', '2027-01-01', '2027-01-08'];
const ESTADOS = ['Nuevo', 'Confirmado', 'Entregado', 'Cancelado'];
// ID de la hoja (está en su URL). Así el código funciona dentro o fuera de la hoja.
const SHEET_ID = '1-16Btkejj37FsEV776MnGsxRQM1XhAzCwhTBtSvG7CI';
function libro_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive(); }
// Las hojas en español usan ";" para separar argumentos: adapta la fórmula al idioma de la hoja.
let SEP_CACHE_ = null;
function fx_(f) {
  if (SEP_CACHE_ === null) {
    const loc = String(libro_().getSpreadsheetLocale() || 'en');
    SEP_CACHE_ = /^(en|ja|zh|ko|th|he|ar|hi)/.test(loc) ? ',' : ';';
  }
  if (SEP_CACHE_ === ',') return f;
  return f.replace(/("[^"]*")|,/g, (m, q) => q ? q : ';');
}
const NOTIFICAR_POR_CORREO = true; // te llega un correo por cada pedido nuevo

const COLS = ['ID', 'Fecha pedido', 'Viernes de entrega', 'Nombre', 'Celular', 'Entrega', 'Dirección / apto',
  'Forma de pago', 'Bowls', 'Chorizos', 'Valor bowls', 'Valor chorizos', 'Total venta',
  'Costo bowls', 'Costo chorizos', 'Costo total', 'Ganancia', 'Estado', 'Pagado', 'Notas', 'Fuera de horario',
  'Domicilio cobrado', 'Costo domicilio', 'Origen', 'Vendedora', 'Nos paga la vendedora', 'Ganancia vendedora'];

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
  s.getRange('A1').setFormula(fx_(
    `=IFERROR(QUERY(Pedidos!A2:U, "select C, count(A), sum(I), sum(I)*${'5'}, sum(J), sum(M), sum(P), sum(Q) ` +
    `where C is not null and R <> 'Cancelado' group by C order by C desc ` +
    `label C 'Viernes', count(A) 'Pedidos', sum(I) 'Bowls', sum(I)*5 'Arepas a preparar', sum(J) 'Chorizos', ` +
    `sum(M) 'Ventas', sum(P) 'Costo producto', sum(Q) 'Ganancia bruta'", 0), "Aún no hay pedidos")`));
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
  filas.forEach((f, i) => { if (f[1]) t.getRange(3 + i, 2).setFormula(fx_(f[1])); });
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
    cierreSiToca_();
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.web) return salida_({ ok: false }); // campo trampa anti-spam
    // Registrar lo que se le pide a Papás (botón "Enviar a Papás" del módulo de Leo): una fila por fecha de entrega
    if (d.accion === 'papas') {
      if (!pinValido_(d.pin)) return salida_({ ok: false, error: 'PIN incorrecto' });
      const fecha = viernesElegido_(d.viernes);
      if (!fecha) return salida_({ ok: false, error: 'Fecha no válida' });
      const pp = libro_().getSheetByName('Papás');
      if (!pp) return salida_({ ok: false, error: 'Falta la pestaña Papás' });
      const clave = Utilities.formatDate(fecha, ZONA, 'yyyy-MM-dd');
      const cant_ = (x) => { const n = Math.floor(Number(x)); return isFinite(n) && n > 0 && n < 100000 ? n : 0; };
      const arepas = cant_(d.arepas), chorizos = cant_(d.chorizos);
      const hoyD = Utilities.parseDate(Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd'), ZONA, 'yyyy-MM-dd');
      const n = Math.max(pp.getLastRow() - 1, 0);
      const filasA = n ? pp.getRange(2, 1, n, 9).getValues() : [];
      let fila = 0;
      for (let i = 0; i < filasA.length; i++) {
        const v = filasA[i][0];
        if (v instanceof Date && Utilities.formatDate(v, ZONA, 'yyyy-MM-dd') === clave && filasA[i][8] === 'Pedido a Papás') { fila = i + 2; break; }
      }
      if (!fila) fila = ultimaFilaReal_(pp) + 1;
      const prm = libro_().getSheetByName(HOJAS.params);
      const cArepa = Number(prm.getRange('B8').getValue()) || 0, cChorizo = Number(prm.getRange('B5').getValue()) || 0;
      pp.getRange(fila, 1, 1, 6).setValues([[fecha, hoyD, arepas, arepas * cArepa, chorizos, chorizos * cChorizo]]);
      pp.getRange(fila, 9).setValue('Pedido a Papás');
      return salida_({ ok: true, fecha: clave, arepas: arepas, chorizos: chorizos });
    }
    // Plata (módulo de Sandra): pagos a papá/mamá, bowls de mamá, domicilio para traer el pedido, gastos de la casa
    if (d.accion === 'movimiento') {
      if (!pinValido_(d.pin)) return salida_({ ok: false, error: 'PIN incorrecto' });
      const ssM = libro_();
      const tipo = String(d.tipo || '');
      const valor = Math.round(Number(d.valor));
      if (!(valor > 0 && valor < 100000000)) return salida_({ ok: false, error: 'Escribe un valor mayor que cero' });
      let fechaM = /^\d{4}-\d{2}-\d{2}$/.test(String(d.fecha || '')) ? Utilities.parseDate(d.fecha, ZONA, 'yyyy-MM-dd') : null;
      if (!fechaM) fechaM = Utilities.parseDate(Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd'), ZONA, 'yyyy-MM-dd');
      const nota = txt_(d.nota, 200);
      if (tipo === 'pago_papa' || tipo === 'pago_mama') {
        const pg = ssM.getSheetByName('Pagos a Papás');
        const f = ultimaFilaReal_(pg) + 1;
        pg.getRange(f, 1, 1, 4).setValues([[fechaM, tipo === 'pago_papa' ? 'Papá' : 'Mamá', valor, nota]]);
      } else if (tipo === 'bowls_mama') {
        const cant = Math.floor(Number(d.cantidad));
        if (!(cant > 0 && cant < 100000)) return salida_({ ok: false, error: 'Escribe cuántos bowls compró' });
        const pp = ssM.getSheetByName('Papás');
        const f = ultimaFilaReal_(pp) + 1;
        pp.getRange(f, 1, 1, 9).setValues([[fechaM, fechaM, '', '', '', '', cant, valor, 'Bowls de mamá' + (nota ? ' · ' + nota : '')]]);
      } else if (tipo === 'domicilio') {
        const c = ssM.getSheetByName('Compras');
        const f = ultimaFilaReal_(c) + 1;
        c.getRange(f, 1, 1, 4).setValues([[fechaM, 'Domicilio de insumos', 1, valor]]);
      } else if (tipo === 'gasto') {
        const g = ssM.getSheetByName(HOJAS.gastos);
        const cats = ['Empleada', 'Mercado', 'Servicios', 'Transporte', 'Otro'];
        const cat = cats.indexOf(d.categoria) >= 0 ? d.categoria : 'Otro';
        const f = ultimaFilaReal_(g) + 1;
        g.getRange(f, 1, 1, 5).setValues([[fechaM, txt_(d.concepto, 120) || cat, cat, valor, nota]]);
      } else {
        return salida_({ ok: false, error: 'Tipo de movimiento no válido' });
      }
      return salida_(Object.assign({ ok: true }, plata_(ssM)));
    }
    // Cambiar el estado de un pedido (cancelar, entregar, reactivar) desde el módulo de Sandra
    if (d.accion === 'estado') {
      if (!pinValido_(d.pin)) return salida_({ ok: false, error: 'PIN incorrecto' });
      const nuevo = String(d.estado || '');
      if (ESTADOS.indexOf(nuevo) < 0) return salida_({ ok: false, error: 'Estado no válido' });
      const hojaP = libro_().getSheetByName(HOJAS.pedidos);
      const n = hojaP.getLastRow() - 1;
      const ids = n > 0 ? hojaP.getRange(2, 1, n, 1).getValues() : [];
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === String(d.id)) {
          hojaP.getRange(i + 2, 18).setValue(nuevo);
          return salida_({ ok: true, id: d.id, estado: nuevo });
        }
      }
      return salida_({ ok: false, error: 'No encontré ese pedido' });
    }
    // Modo Sandra: pedidos que toma ella directamente (requiere PIN guardado en Propiedades del script)
    const manual = d.modo === 'sandra';
    if (manual && !pinValido_(d.pin)) return salida_({ ok: false, error: 'PIN incorrecto' });

    const id = txt_(d.id, 20);
    const nombre = txt_(d.nombre, 80);
    const bowls = ent_(d.bowls), chorizos = ent_(d.chorizos);
    if (!id || !nombre || (bowls + chorizos) === 0) return salida_({ ok: false, error: 'Faltan datos: nombre y al menos un producto' });

    const ss = libro_();
    if (ss.getSpreadsheetTimeZone() !== ZONA) ss.setSpreadsheetTimeZone(ZONA);
    const ped = ss.getSheetByName(HOJAS.pedidos);
    // Evita duplicados si se toca el botón dos veces
    if (ped.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext()) return salida_({ ok: true, dup: true, id: id });

    const p = ss.getSheetByName(HOJAS.params).getRange('B2:B5').getValues().map(r => Number(r[0]) || 0);
    const [precioBowl, precioChorizo, costoBowl, costoChorizo] = p;
    const ahora = new Date();
    let entrega = viernesDeEntrega_(ahora);
    if (manual) {
      const elegido = viernesElegido_(d.viernes);
      entrega = { fecha: elegido || entrega.fecha, fueraDeHorario: false };
    }
    const estados = ['Nuevo', 'Confirmado', 'Entregado', 'Cancelado'];
    const estado = manual ? (estados.indexOf(d.estado) >= 0 ? d.estado : 'Confirmado') : 'Nuevo';
    const pagado = manual ? d.pagado === true : false;
    const domCobrado = manual ? num_(d.domCobrado) : 0;
    const domCosto = manual ? num_(d.domCosto) : 0;

    // ¿La zona la atiende una vendedora (Fusagasugá, La Calera…)? → precios de esa zona y su margen
    const vend = vendedoraPorZona_(ss, d.entrega);
    const pB = vend ? vend.clienteBowl || precioBowl : precioBowl;
    const pC = vend ? vend.clienteChorizo || precioChorizo : precioChorizo;
    const vB = bowls * pB, vC = chorizos * pC;
    const cB = bowls * costoBowl, cC = chorizos * costoChorizo;
    const nosPaga = vend ? bowls * vend.bowl + chorizos * vend.chorizo : 0;
    const ganVend = vend ? (vB + vC) - nosPaga : 0;
    ped.appendRow([
      id, ahora, entrega.fecha, nombre, "'" + txt_(d.celular, 20), txt_(d.entrega, 80), txt_(d.direccion, 120),
      txt_(d.pago, 30), bowls, chorizos, vB, vC, vB + vC, cB, cC, cB + cC, 0,
      estado, pagado, txt_(d.notas, 300), entrega.fueraDeHorario ? 'Sí' : '', domCobrado, domCosto,
      manual ? 'Sandra' : 'Página', vend ? vend.nombre : '', nosPaga, ganVend
    ]);
    const fila = ultimaFilaReal_(ped);
    ped.getRange(fila, 19).insertCheckboxes();
    formulasPago_(ped, fila);
    if (pagado) ped.getRange(fila, 19).setValue(true);
    // Ganancia nuestra = venta + domicilio cobrado - costo producto - costo domicilio - ganancia de la vendedora
    ped.getRange(fila, 17).setFormula(fx_(`=M${fila}+V${fila}-P${fila}-W${fila}-AA${fila}`));

    if (NOTIFICAR_POR_CORREO && !manual) {
      try {
        MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
          `Nuevo pedido ${id} · ${nombre} · $${(vB + vC).toLocaleString('es-CO')}`,
          `${bowls} bowl(s), ${chorizos} chorizo(s)${vend ? '\nVendedora: ' + vend.nombre + ' (nos paga $' + nosPaga.toLocaleString('es-CO') + ')' : ''}\nEntrega: ${d.entrega} ${d.direccion || ''}\nCelular: ${d.celular}\nPago: ${d.pago}\nNotas: ${d.notas || '-'}\n\nHoja: ${ss.getUrl()}`);
      } catch (err) { /* si falla el correo, el pedido igual queda guardado */ }
    }
    return salida_({ ok: true, id: id, total: vB + vC, vendedora: vend ? vend.nombre : '',
      viernes: Utilities.formatDate(entrega.fecha, ZONA, 'yyyy-MM-dd') });
  } catch (err) {
    return salida_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// GET ?accion=semana&pin=XXXX → pedidos del próximo viernes (para el módulo de Sandra)
function doGet(e) {
  const q = (e && e.parameter) || {};
  if (q.accion) { const lk = LockService.getScriptLock(); if (lk.tryLock(20000)) { try { cierreSiToca_(); } finally { lk.releaseLock(); } } }
  if (q.accion === 'plata') {
    if (!pinValido_(q.pin)) return salida_({ ok: false, error: 'PIN incorrecto' });
    return salida_(Object.assign({ ok: true }, plata_(libro_())));
  }
  if (q.accion !== 'semana') return salida_({ ok: true, mensaje: 'Servicio de pedidos de Las arepas de Juanchis activo' });
  if (!pinValido_(q.pin)) return salida_({ ok: false, error: 'PIN incorrecto' });
  const ss = libro_();
  const ped = ss.getSheetByName(HOJAS.pedidos);
  const ult = ultimaFilaReal_(ped);
  const objetivo = q.viernes && /^\d{4}-\d{2}-\d{2}$/.test(q.viernes) ? q.viernes
    : Utilities.formatDate(viernesDeEntrega_(new Date()).fecha, ZONA, 'yyyy-MM-dd');
  const lista = [];
  let bowls = 0, chorizos = 0, total = 0;
  if (ult >= 2) {
    ped.getRange(2, 1, ult - 1, 25).getValues().forEach(r => {
      const v = r[2] instanceof Date ? Utilities.formatDate(r[2], ZONA, 'yyyy-MM-dd') : '';
      if (v !== objetivo) return;
      if (r[17] !== 'Cancelado') { bowls += Number(r[8]) || 0; chorizos += Number(r[9]) || 0; total += Number(r[12]) || 0; }
      lista.push({ id: r[0], nombre: r[3], bowls: r[8], chorizos: r[9], entrega: r[5], direccion: r[6],
        estado: r[17], pagado: r[18] === true, origen: r[23] || 'Página', vendedora: r[24] || '' });
    });
  }
  return salida_({ ok: true, viernes: objetivo, pedidos: lista, bowls: bowls, arepas: bowls * 5, chorizos: chorizos, total: total });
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
  let destino = Utilities.formatDate(new Date(Date.UTC(hoy[0], hoy[1] - 1, hoy[2] + dias, 12)), 'UTC', 'yyyy-MM-dd');
  while (VIERNES_CERRADOS.indexOf(destino) >= 0) {   // vacaciones: pasa al siguiente viernes con entrega
    dias += 7;
    destino = Utilities.formatDate(new Date(Date.UTC(hoy[0], hoy[1] - 1, hoy[2] + dias, 12)), 'UTC', 'yyyy-MM-dd');
  }
  return { fecha: Utilities.parseDate(destino, ZONA, 'yyyy-MM-dd'), fueraDeHorario: !abierto };
}
function pinValido_(pin) {
  const guardado = PropertiesService.getScriptProperties().getProperty('PIN_SANDRA');
  return !!guardado && String(pin || '') === guardado;
}
function viernesElegido_(txt) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(txt || ''))) return null;
  const f = Utilities.parseDate(txt, ZONA, 'yyyy-MM-dd');
  const dias = (f.getTime() - Date.now()) / 86400000;
  const esViernes = Utilities.formatDate(f, ZONA, 'u') === '5' && VIERNES_CERRADOS.indexOf(txt) < 0;
  if (!(esViernes || FECHAS_ESPECIALES.indexOf(txt) >= 0) || dias < -2 || dias > 35) return null;
  return f;
}
function sinTildes_(t) { return String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase(); }
// Busca en la pestaña Vendedoras la zona que aparece en el texto de entrega
function vendedoraPorZona_(ss, entrega) {
  const h = ss.getSheetByName('Vendedoras');
  if (!h || h.getLastRow() < 2) return null;
  const e = sinTildes_(entrega);
  const filas = h.getRange(2, 1, h.getLastRow() - 1, 8).getValues();
  for (const r of filas) {
    const zona = sinTildes_(r[0]);
    if (!zona || r[7] === false) continue;
    if (e.indexOf(zona) >= 0) return { zona: r[0], nombre: String(r[1] || r[0]), bowl: Number(r[3]) || 0, chorizo: Number(r[4]) || 0,
      clienteBowl: Number(r[5]) || 0, clienteChorizo: Number(r[6]) || 0 };
  }
  return null;
}
// Última fila con ID en la columna A (getLastRow cuenta filas con fórmulas vacías)
// Saldos con Papás y últimos movimientos de plata (para el módulo de Sandra)
function plata_(ss) {
  SpreadsheetApp.flush();
  const pp = ss.getSheetByName('Papás');
  const saldo = pp.getRange('L4:N4').getValues()[0];
  const mov = [];
  const fmt = (v) => v instanceof Date ? Utilities.formatDate(v, ZONA, 'yyyy-MM-dd') : '';
  const leer = (sh, cols) => { const n = ultimaFilaReal_(sh) - 1; return n > 0 ? sh.getRange(2, 1, n, cols).getValues() : []; };
  leer(ss.getSheetByName('Pagos a Papás'), 4).forEach(r => mov.push({ fecha: fmt(r[0]), texto: 'Pago a ' + (r[1] === 'Papá' ? 'papá' : 'mamá'), valor: r[2], tipo: 'pago' }));
  leer(pp, 9).forEach(r => { if (Number(r[6]) > 0) mov.push({ fecha: fmt(r[0]), texto: r[6] + ' bowls de mamá', valor: r[7], tipo: 'deuda' }); });
  leer(ss.getSheetByName('Compras'), 5).forEach(r => { if (r[1] === 'Domicilio de insumos') mov.push({ fecha: fmt(r[0]), texto: 'Domicilio para traer el pedido', valor: r[4] || r[3], tipo: 'gasto' }); });
  leer(ss.getSheetByName(HOJAS.gastos), 4).forEach(r => mov.push({ fecha: fmt(r[0]), texto: 'Casa: ' + (r[1] || r[2]), valor: r[3], tipo: 'casa' }));
  mov.sort((a, b) => a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : 0);
  return { papa: Number(saldo[0]) || 0, mama: Number(saldo[1]) || 0, total: Number(saldo[2]) || 0, movimientos: mov.slice(0, 12) };
}

function ultimaFilaReal_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return 1;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]).trim() !== '') return i + 2;
  return 1;
}
// Total recibido (AF) y cuadre (AG) de una fila: lo que debe pagar = venta + domicilio cobrado
// (si es de vendedora, lo que ella nos paga + domicilio)
function formulasPago_(ped, fila) {
  const debe = `IF(Y${fila}<>"",Z${fila},M${fila})+V${fila}`;
  ped.getRange(fila, 32).setFormula(fx_(`=N(AB${fila})+N(AC${fila})+N(AD${fila})+N(AE${fila})`));
  ped.getRange(fila, 33).setFormula(fx_(`=IF(R${fila}="Cancelado","",IF(AF${fila}=0,"Sin registrar",IF(AF${fila}>=${debe},IF(AF${fila}=${debe},"OK","OK · vueltas $"&FIXED(AF${fila}-(${debe}),0)),"Falta $"&FIXED(${debe}-AF${fila},0))))`));
}
function num_(v) { const n = Math.round(Number(v)); return isFinite(n) && n >= 0 && n < 1000000 ? n : 0; }
function hoja_(ss, nombre) { return ss.getSheetByName(nombre) || ss.insertSheet(nombre); }
function estiloEncabezado_(r) { r.setBackground('#09366B').setFontColor('#FFFFFF').setFontWeight('bold'); }
function txt_(v, max) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, max).trim(); }
function ent_(v) { const n = Math.floor(Number(v)); return isFinite(n) && n > 0 && n < 100 ? n : 0; }
function salida_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ======================= CONTABILIDAD (v2) =======================
// Ejecutar UNA vez desde el editor: agrega Compras, columnas de domicilio y rehace el Tablero.
// No borra pedidos ni gastos existentes.
function actualizarContabilidad() {
  const ss = libro_();
  const NAVYc = '#09366B', YELc = '#FFC753', MON = '$#,##0';

  // --- Compras (insumos y domicilios de insumos) ---
  // Compras: Fecha | Tipo | Cantidad | Valor pagado (solo si varía) | Valor total (auto) | Valor unitario (auto)
  let c = ss.getSheetByName('Compras');
  if (!c) c = ss.insertSheet('Compras');
  if (String(c.getRange('C1').getValue()) === 'Descripción') {
    // versión anterior: pasar Cantidad (D) y Valor total (E) a las columnas nuevas, sin perder datos
    const n = Math.max(c.getLastRow() - 1, 0);
    const viejos = n ? c.getRange(2, 1, n, 8).getValues() : [];
    c.getRange('A:H').clearDataValidations();
    c.clear();
    if (n) c.getRange(2, 1, n, 4).setValues(viejos.map(r => {
      const tipo = r[1], cant = r[3], total = r[4];
      const automatico = (tipo === 'Arepas' || tipo === 'Chorizos');
      return [r[0], tipo, cant, automatico ? '' : total];   // arepas y chorizos se calculan solos
    }));
  }
  c.getRange('A1:D1').setValues([['Fecha', 'Tipo', 'Cantidad (unidades)', 'Valor pagado (solo bowls, domicilio u otro)']]);
  c.getRange('E1').setFormula(fx_('={"Valor total";ARRAYFORMULA(IF(B2:B="","",IF(D2:D<>"",D2:D,IF(B2:B="Arepas",C2:C*\'Parámetros\'!B8,IF(B2:B="Chorizos",C2:C*\'Parámetros\'!B5,0)))))}'));
  c.getRange('F1').setFormula(fx_('={"Valor unitario";ARRAYFORMULA(IF(E2:E="","",IF(N(C2:C)=0,E2:E,E2:E/C2:C)))}'));
  estiloEncabezado_(c.getRange('A1:F1'));
  c.getRange('E1:F1').setBackground('#3A5D8F');
  c.setFrozenRows(1);
  c.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
  c.getRange('D2:F').setNumberFormat(MON);
  c.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Paquete de bowls', 'Domicilio de insumos', 'Otro insumo'], true).build());
  c.getRange('A1').setNote('Arepas y chorizos de Papás NO van aquí: van en la pestaña Papás (se llena sola con el botón "Enviar a Papás"). Aquí: bowls, domicilios de insumos y otros.');
  c.getRange('C1').setNote('Arepas: número de arepas. Chorizos: número de chorizos. Paquete de bowls: bowls del paquete (ej. 50). Domicilio de insumos: 1.');
  c.getRange('D1').setNote('Arepas y chorizos: déjalo vacío, el valor se calcula con Parámetros. Escríbelo solo para bowls, domicilio de insumos u otro, o si pagaste un precio distinto.');
  c.getRange('B1').setNote('Domicilio de insumos = lo que pagas para que te traigan las arepas/insumos (NO es el domicilio al cliente).');
  c.setColumnWidth(1, 100); c.setColumnWidth(2, 170); c.setColumnWidth(3, 150); c.setColumnWidth(4, 290);
  c.setColumnWidth(5, 120); c.setColumnWidth(6, 120);
  if (c.getMaxColumns() > 6) c.deleteColumns(7, c.getMaxColumns() - 6);

  // --- Parámetros: costo por bowl calculado ---
  const p = ss.getSheetByName(HOJAS.params);
  p.getRange('A8:C9').setValues([
    ['Costo por arepa', 1000, 'Lo que te cuesta cada arepa. Cámbialo si sube.'],
    ['Costo empaque por bowl', '', 'Automático: valor de los últimos bowls que compró mamá. Mientras no anoten ninguno, usa $1.000']
  ]);
  p.getRange('B9').setFormula(fx_(`=IFERROR(ARRAYFORMULA(LOOKUP(2,1/('Papás'!G2:G>0),'Papás'!H2:H/'Papás'!G2:G)),IFERROR(INDEX(FILTER(Compras!F2:F,Compras!B2:B="Paquete de bowls"),COUNTIF(Compras!B2:B,"Paquete de bowls")),1000))`));
  p.getRange('A4').setValue('Costo por bowl');
  p.getRange('B4').setFormula(fx_('=B6*B8+B9')).setBackground(null);
  p.getRange('C4').setValue('Automático: arepas por bowl × costo por arepa + empaque');
  p.getRange('B8:B9').setNumberFormat(MON);
  p.getRange('B8').setBackground('#FFF3C4');
  p.getRange('B5').setBackground('#FFF3C4');

  // --- Ganancia acumulada antes del sistema ---
  if (String(p.getRange('A10').getValue()) !== 'Ganancia antes del sistema') {
    p.getRange('A10:C10').setValues([['Ganancia antes del sistema', 0, 'Ganancia de las ventas anteriores a la página y los módulos (dic 2026). Se suma en el Tablero.']]);
  }
  p.getRange('B10').setNumberFormat(MON).setBackground('#FFF3C4');

  // --- Vendedoras (distribuidoras por zona) ---
  let vd = ss.getSheetByName('Vendedoras');
  if (!vd) {
    vd = ss.insertSheet('Vendedoras');
    vd.getRange('A2:H3').setValues([
      ['Fusagasugá', 'Vendedora Fusagasugá', '', 8000, 3000, '', '', true],
      ['La Calera', 'Vendedora La Calera', '', 8000, 3000, '', '', true]
    ]);
  }
  vd.getRange('A1:H1').setValues([['Zona', 'Nombre', 'WhatsApp', 'Precio bowl a la vendedora', 'Precio chorizo a la vendedora',
    'Precio bowl al cliente (vacío = el normal)', 'Precio chorizo al cliente (vacío = el normal)', 'Activa']]);
  estiloEncabezado_(vd.getRange('A1:H1'));
  vd.setFrozenRows(1);
  vd.getRange('D2:G').setNumberFormat(MON);
  vd.getRange(2, 8, Math.max(vd.getLastRow() - 1, 1), 1).insertCheckboxes();
  vd.getRange('B2:B').setBackground('#FFF3C4'); vd.getRange('D2:E').setBackground('#FFF3C4');
  vd.getRange('A1').setNote('La zona debe aparecer en la opción de entrega que elige el cliente (ej. "Fusagasugá").');
  vd.getRange('D1').setNote('Lo que la vendedora te paga por cada bowl. Su ganancia = precio al cliente − este valor.');
  vd.setColumnWidths(1, 8, 170);

  // --- Pedidos: columnas de domicilio ---
  const ped = ss.getSheetByName(HOJAS.pedidos);
  ped.getRange('V1:AA1').setValues([['Domicilio cobrado', 'Costo domicilio', 'Origen', 'Vendedora', 'Nos paga la vendedora', 'Ganancia vendedora']]);
  estiloEncabezado_(ped.getRange('A1:AA1'));
  ped.getRange('V2:W').setNumberFormat(MON);
  ped.getRange('Z2:AA').setNumberFormat(MON);
  ped.getRange('Z1').setNote('Pedidos de Fusagasugá / La Calera: lo que la vendedora nos debe pagar (precio a la vendedora × cantidad).');
  ped.getRange('AA1').setNote('Lo que gana la vendedora en ese pedido (precio al cliente − lo que nos paga).');
  ped.setColumnWidth(25, 170); ped.setColumnWidth(26, 150); ped.setColumnWidth(27, 140);

  // --- Pedidos: cómo pagó el cliente (AB:AE) y cuadre (AF:AG) ---
  if (ped.getMaxColumns() < 33) ped.insertColumnsAfter(ped.getMaxColumns(), 33 - ped.getMaxColumns());
  ped.getRange('AB1:AE1').setValues([['Nequi', 'Daviplata', 'Billetes', 'Monedas']]);
  // Lo que debe pagar: venta + domicilio cobrado (si es de una vendedora, lo que ella nos paga)
  // Fórmulas por fila (no ARRAYFORMULA: llenaría 1000 filas y los pedidos nuevos quedarían al final de la hoja)
  ped.getRange('AF1:AG1').setValues([['Total recibido', 'Cuadre del pago']]);
  estiloEncabezado_(ped.getRange('AB1:AG1'));
  ped.getRange('AB1:AE1').setBackground('#1F7A4D');
  ped.getRange('AB2:AF').setNumberFormat(MON);
  ped.getRange('AB2:AE').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).setHelpText('Valor en pesos, sin puntos. Ej: 11000').build());
  ped.getRange('AB1').setNote('Cómo pagó el cliente: escribe cuánto llegó por cada medio. La suma (AF) debe ser igual o mayor que la venta + domicilio cobrado (si es mayor, la diferencia son vueltas).');
  ped.setColumnWidths(28, 4, 110); ped.setColumnWidth(32, 130); ped.setColumnWidth(33, 170);
  const reglas = ped.getConditionalFormatRules().filter(r => !r.getRanges().some(g => g.getA1Notation().indexOf('AG') === 0));
  const rg = ped.getRange('AG2:AG');
  reglas.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Falta').setBackground('#F9BEBE').setFontColor('#9B1C1C').setBold(true).setRanges([rg]).build());
  reglas.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('OK').setBackground('#CAECC8').setFontColor('#1F5E2E').setRanges([rg]).build());
  ped.setConditionalFormatRules(reglas);

  // --- Papás: todo lo que se le debe a papá (arepas) y a mamá (chorizos y bowls) ---
  let pp = ss.getSheetByName('Papás');
  if (!pp) pp = ss.insertSheet('Papás');
  const n0 = Math.max(ultimaFilaReal_(pp) - 1, 0);
  if (String(pp.getRange('G1').getValue()) === 'Pagado a papá') {        // versión 1: casillas, notas en I
    const notas = n0 ? pp.getRange(2, 9, n0, 1).getValues() : [];
    pp.getRange(2, 7, pp.getMaxRows() - 1, 8).clearDataValidations().clearContent();
    pp.getRange('G1:N1').clearContent();
    if (n0) pp.getRange(2, 9, n0, 1).setValues(notas);
  } else if (String(pp.getRange('G1').getValue()) === 'Notas') {      // versión 2: notas en G, saldo en I:L
    const notas = n0 ? pp.getRange(2, 7, n0, 1).getValues() : [];
    pp.getRange(2, 7, pp.getMaxRows() - 1, 8).clearContent();
    pp.getRange('G1:N1').clearContent();
    if (n0) pp.getRange(2, 9, n0, 1).setValues(notas);
  }
  pp.getRange('A1:I1').setValues([['Fecha', 'Fecha del pedido', 'Arepas (papá)', 'Le debemos a papá', 'Chorizos (mamá)',
    'Le debemos a mamá (chorizos)', 'Bowls (mamá)', 'Le debemos a mamá (bowls)', 'Notas']]);
  estiloEncabezado_(pp.getRange('A1:I1'));
  pp.setFrozenRows(1);
  pp.getRange('A2:B').setNumberFormat('ddd dd/mm/yyyy');
  ['D2:D', 'F2:F', 'H2:H'].forEach(r => pp.getRange(r).setNumberFormat(MON));
  pp.getRange('A1').setNote('Todo lo que se le debe a papá y a mamá. Los pedidos los anota solo el botón "Enviar a Papás" (módulo de Leo); los bowls que compra mamá los anota Sandra en su módulo (pestaña Plata). También se puede escribir a mano.');
  pp.getRange('D1').setNote('Arepas × costo por arepa del día (Parámetros B8).');
  pp.getRange('F1').setNote('Chorizos × costo por chorizo del día (Parámetros B5).');
  pp.getRange('H1').setNote('Lo que costaron los bowls que compró mamá.');
  pp.setColumnWidths(1, 2, 130); pp.setColumnWidths(3, 6, 125); pp.setColumnWidth(9, 240);

  // --- Pagos a Papás: cada vez que se les paga (total o abono) ---
  let pg = ss.getSheetByName('Pagos a Papás');
  if (!pg) pg = ss.insertSheet('Pagos a Papás');
  pg.getRange('A1:D1').setValues([['Fecha del pago', 'A quién', 'Valor pagado', 'Notas']]);
  estiloEncabezado_(pg.getRange('A1:D1'));
  pg.setFrozenRows(1);
  pg.getRange('A2:A').setNumberFormat('ddd dd/mm/yyyy');
  pg.getRange('C2:C').setNumberFormat(MON);
  pg.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Papá', 'Mamá'], true).setAllowInvalid(false).build());
  pg.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation().requireNumberGreaterThan(0).setAllowInvalid(false).setHelpText('Valor en pesos, sin puntos. Ej: 50000').build());
  pg.getRange('A1').setNote('Anota aquí cada vez que les pagues a papá o a mamá, aunque sea un abono. El saldo se descuenta solo.');
  pg.setColumnWidth(1, 150); pg.setColumnWidth(2, 110); pg.setColumnWidth(3, 130); pg.setColumnWidth(4, 260);

  // --- Saldo con cada uno (en Papás, a la derecha) ---
  pp.getRange('K1:N1').setValues([['Saldo', 'Papá', 'Mamá', 'Total']]);
  pp.getRange('K2:K4').setValues([['Lo que se les ha pedido'], ['Lo que se les ha pagado'], ['Les debemos hoy']]);
  pp.getRange('L2').setFormula(fx_('=SUM(D2:D)'));
  pp.getRange('M2').setFormula(fx_('=SUM(F2:F)+SUM(H2:H)'));
  pp.getRange('L3').setFormula(fx_(`=SUMIFS('Pagos a Papás'!C2:C,'Pagos a Papás'!B2:B,"Papá")`));
  pp.getRange('M3').setFormula(fx_(`=SUMIFS('Pagos a Papás'!C2:C,'Pagos a Papás'!B2:B,"Mamá")`));
  pp.getRange('L4').setFormula('=L2-L3'); pp.getRange('M4').setFormula('=M2-M3');
  ['2', '3', '4'].forEach(r => pp.getRange('N' + r).setFormula(`=L${r}+M${r}`));
  pp.getRange('L2:N4').setNumberFormat(MON);
  estiloEncabezado_(pp.getRange('K1:N1'));
  pp.getRange('K4:N4').setFontWeight('bold').setBackground('#FFF3C4');
  pp.setColumnWidth(10, 30); pp.setColumnWidth(11, 190); pp.setColumnWidths(12, 3, 110);

  // --- Gastos: plata de las ganancias que se usa en la casa ---
  const g = ss.getSheetByName(HOJAS.gastos);
  g.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Empleada', 'Mercado', 'Servicios', 'Transporte', 'Otro'], true).build());
  g.getRange('A1').setNote('Plata de las ganancias que se usa para la casa (empleada, mercado, servicios...). Sandra lo anota desde su módulo, pestaña Plata.');

  ped.getRange('V1').setNote('Lo que el cliente te paga por el domicilio (ej. cuando es "Otro lugar"). En zonas gratis: 0.');
  ped.getRange('W1').setNote('Lo que TÚ pagas por llevar el pedido (InDrive, DiDi, etc.).');
  ped.setColumnWidth(22, 130); ped.setColumnWidth(23, 120);
  SpreadsheetApp.flush();

  // Pedidos existentes: costo con los parámetros actuales (solo si estaba en 0) y ganancia como fórmula
  const ult = ultimaFilaReal_(ped);
  // Limpia restos en filas sin pedido (fórmulas o ceros de versiones anteriores)
  if (ped.getMaxRows() > ult) ped.getRange(ult + 1, 2, ped.getMaxRows() - ult, ped.getMaxColumns() - 1).clearContent();
  if (ult >= 2) {
    const costoBowl = Number(p.getRange('B4').getValue()) || 0;
    const costoChorizo = Number(p.getRange('B5').getValue()) || 0;
    const datos = ped.getRange(2, 9, ult - 1, 8).getValues(); // I..P
    for (let i = 0; i < datos.length; i++) {
      const fila = i + 2, bowls = Number(datos[i][0]) || 0, chor = Number(datos[i][1]) || 0;
      if (!(Number(datos[i][7]) > 0) && (bowls + chor) > 0) {
        const n = bowls * costoBowl, o = chor * costoChorizo;
        ped.getRange(fila, 14, 1, 3).setValues([[n, o, n + o]]);
      }
      const vw = ped.getRange(fila, 22, 1, 2).getValues()[0];
      ped.getRange(fila, 22, 1, 2).setValues([[vw[0] === '' ? 0 : vw[0], vw[1] === '' ? 0 : vw[1]]]);
      const za = ped.getRange(fila, 26, 1, 2).getValues()[0];
      ped.getRange(fila, 26, 1, 2).setValues([[za[0] === '' ? 0 : za[0], za[1] === '' ? 0 : za[1]]]);
      ped.getRange(fila, 17).setFormula(fx_(`=M${fila}+V${fila}-P${fila}-W${fila}-AA${fila}`));
      formulasPago_(ped, fila);
    }
  }

  // --- Resumen semanal ---
  const s = ss.getSheetByName(HOJAS.semanal);
  s.clear();
  s.getRange('A1').setFormula(fx_(
    '=IFERROR(QUERY(Pedidos!A2:W, "select C, count(A), sum(I), sum(I)*5, sum(J), sum(M), sum(V), sum(P), sum(W), sum(Q) ' +
    "where C is not null and R <> 'Cancelado' group by C order by C desc " +
    "label C 'Viernes', count(A) 'Pedidos', sum(I) 'Bowls', sum(I)*5 'Arepas', sum(J) 'Chorizos', sum(M) 'Ventas', " +
    "sum(V) 'Domicilios cobrados', sum(P) 'Costo producto', sum(W) 'Domicilios pagados', sum(Q) 'Ganancia'\", 0), \"Aún no hay pedidos\")"));
  estiloEncabezado_(s.getRange('A1:J1'));
  s.getRange('A2:A').setNumberFormat('ddd dd/mm/yyyy');
  s.getRange('F2:J').setNumberFormat(MON);
  s.setFrozenRows(1);
  s.setColumnWidths(1, 10, 130);

  // --- Resumen por vendedora ---
  const rv = hoja_(ss, 'Por vendedora');
  rv.clear();
  rv.getRange('A1').setFormula(fx_(
    '=IFERROR(QUERY(Pedidos!A2:AA, "select Y, C, count(A), sum(I), sum(J), sum(M), sum(Z), sum(AA) ' +
    "where Y is not null and Y <> '' and R <> 'Cancelado' group by Y, C order by C desc, Y " +
    "label Y 'Vendedora', C 'Viernes', count(A) 'Pedidos', sum(I) 'Bowls', sum(J) 'Chorizos', sum(M) 'Venta al cliente', " +
    "sum(Z) 'Nos paga', sum(AA) 'Su ganancia'\", 0), \"Aún no hay pedidos de vendedoras\")"));
  estiloEncabezado_(rv.getRange('A1:H1'));
  rv.getRange('B2:B').setNumberFormat('ddd dd/mm/yyyy');
  rv.getRange('F2:H').setNumberFormat(MON);
  rv.setFrozenRows(1);
  rv.setColumnWidths(1, 8, 140);

  // --- Tablero ---
  const t = ss.getSheetByName(HOJAS.tablero);
  t.clear();
  t.getRange('A1').setValue('Las arepas de Juanchis — Tablero').setFontSize(18).setFontWeight('bold').setFontColor(NAVYc);
  const NC = '"<>Cancelado"';
  const filas = [
    ['INGRESOS (todo el tiempo)', ''],                                                        // 3
    ['Pedidos', `=COUNTIFS(Pedidos!A2:A,"<>",Pedidos!R2:R,${NC})`],                          // 4
    ['Ventas de producto', `=SUMIFS(Pedidos!M2:M,Pedidos!R2:R,${NC})`],                       // 5
    ['Domicilios cobrados a clientes', `=SUMIFS(Pedidos!V2:V,Pedidos!R2:R,${NC})`],           // 6
    ['Total ingresos', '=B5+B6'],                                                             // 7
    ['', ''],                                                                                 // 8
    ['COSTOS Y GASTOS (lo que sale de tu bolsillo)', ''],                                     // 9
    ['Compra de arepas (Compras + Papás)', `=SUMIFS(Compras!E2:E,Compras!B2:B,"Arepas")+SUMIFS('Papás'!D2:D,'Papás'!I2:I,"<>Saldo anterior*")`], // 10
    ['Compra de bowls (mamá + Compras)', `=SUMIFS(Compras!E2:E,Compras!B2:B,"Paquete de bowls")+SUM('Papás'!H2:H)`], // 11
    ['Compra de chorizos (Compras + Papás)', `=SUMIFS(Compras!E2:E,Compras!B2:B,"Chorizos")+SUMIFS('Papás'!F2:F,'Papás'!I2:I,"<>Saldo anterior*")`], // 12
    ['Otros insumos', '=SUMIFS(Compras!E2:E,Compras!B2:B,"Otro insumo")'],                    // 13
    ['Domicilios de insumos (lo que te traen)', '=SUMIFS(Compras!E2:E,Compras!B2:B,"Domicilio de insumos")'], // 14
    ['Domicilios a clientes (lo que pagas)', `=SUMIFS(Pedidos!W2:W,Pedidos!R2:R,${NC})`],     // 15
    ['Ganancia de las vendedoras', '=SUMIFS(Pedidos!AA2:AA,Pedidos!R2:R,"<>Cancelado")'],    // 16
    ['Total costos y gastos', '=SUM(B10:B16)'],                                               // 17
    ['', ''],                                                                                 // 18
    ['GANANCIA NETA (ingresos − costos)', '=B7-B17'],                                         // 19
    ['Margen neto', '=IFERROR(B19/B7,0)'],                                                    // 20
    ['Por cobrar (no pagado)', `=SUMIFS(Pedidos!M2:M,Pedidos!S2:S,FALSE,Pedidos!R2:R,${NC},Pedidos!A2:A,"<>",Pedidos!Y2:Y,"")+SUMIFS(Pedidos!Z2:Z,Pedidos!S2:S,FALSE,Pedidos!R2:R,${NC},Pedidos!Y2:Y,"<>")+SUMIFS(Pedidos!V2:V,Pedidos!S2:S,FALSE,Pedidos!R2:R,${NC},Pedidos!A2:A,"<>")`], // 21
    ['', ''],                                                                                 // 22
    ['POR UNIDAD (costos de hoy)', ''],                                                       // 23
    ['Costo de las arepas de 1 bowl', "='Parámetros'!B6*'Parámetros'!B8"],                    // 24
    ['Costo del empaque (último paquete)', "='Parámetros'!B9"],                               // 25
    ['Costo total por bowl', "='Parámetros'!B4"],                                             // 26
    ['Ganancia por bowl', "='Parámetros'!B2-'Parámetros'!B4"],                                // 27
    ['Ganancia por chorizo', "='Parámetros'!B3-'Parámetros'!B5"],                             // 28
    ['', ''],                                                                                 // 29
    ['INVENTARIO (aproximado)', ''],                                                          // 30
    ['Arepas compradas', `=SUMIFS(Compras!C2:C,Compras!B2:B,"Arepas")+SUM('Papás'!C2:C)`],     // 31
    ['Arepas vendidas', `=SUMIFS(Pedidos!I2:I,Pedidos!R2:R,${NC})*'Parámetros'!B6`],          // 32
    ['Arepas disponibles', '=B31-B32'],                                                       // 33
    ['Bowls (empaques) comprados', `=SUMIFS(Compras!C2:C,Compras!B2:B,"Paquete de bowls")+SUM('Papás'!G2:G)`], // 34
    ['Bowls usados', `=SUMIFS(Pedidos!I2:I,Pedidos!R2:R,${NC})`],                             // 35
    ['Bowls disponibles', '=B34-B35'],                                                        // 36
    ['', ''],                                                                                 // 37
    ['PRÓXIMO VIERNES', '=TODAY()+MOD(5-WEEKDAY(TODAY(),2),7)'],                              // 38
    ['Pedidos', `=COUNTIFS(Pedidos!C2:C,B38,Pedidos!R2:R,${NC})`],                            // 39
    ['Bowls', `=SUMIFS(Pedidos!I2:I,Pedidos!C2:C,B38,Pedidos!R2:R,${NC})`],                   // 40
    ['Arepas a preparar', "=B40*'Parámetros'!B6"],                                            // 41
    ['Chorizos', `=SUMIFS(Pedidos!J2:J,Pedidos!C2:C,B38,Pedidos!R2:R,${NC})`],                // 42
    ['Ventas de ese viernes', `=SUMIFS(Pedidos!M2:M,Pedidos!C2:C,B38,Pedidos!R2:R,${NC})`],   // 43
    ['Pedidos sin confirmar', '=COUNTIFS(Pedidos!C2:C,B38,Pedidos!R2:R,"Nuevo")'],            // 44
    ['', ''],                                                                                 // 45
    ['CÓMO TE PAGARON (todo el tiempo)', ''],                                                 // 46
    ['Nequi', `=SUMIFS(Pedidos!AB2:AB,Pedidos!R2:R,${NC})`],                                  // 47
    ['Daviplata', `=SUMIFS(Pedidos!AC2:AC,Pedidos!R2:R,${NC})`],                              // 48
    ['Efectivo: billetes', `=SUMIFS(Pedidos!AD2:AD,Pedidos!R2:R,${NC})`],                     // 49
    ['Efectivo: monedas', `=SUMIFS(Pedidos!AE2:AE,Pedidos!R2:R,${NC})`],                      // 50
    ['Total recibido', '=SUM(B47:B50)'],                                                      // 51
    ['Pedidos con pago que no cuadra', `=COUNTIF(Pedidos!AG2:AG,"Falta*")`],                   // 52
    ['', ''],                                                                                 // 53
    ['PAPÁS (proveedores)', ''],                                                              // 54
    ['Le debemos a papá (arepas)', "='Papás'!L4"],                                            // 55
    ['Le debemos a mamá (chorizos y bowls)', "='Papás'!M4"],                                  // 56
    ['Total por pagar a Papás', '=B55+B56'],                                                  // 57
    ['', ''],                                                                                 // 58
    ['GANANCIA ACUMULADA', ''],                                                               // 59
    ['Antes del sistema (ventas anteriores)', "='Parámetros'!B10"],                           // 60
    ['Con el sistema (ganancia neta de arriba)', '=B19'],                                     // 61
    ['Ganancia total del negocio', '=B60+B61'],                                               // 62
    ['Gastos de la casa (pestaña Gastos)', '=SUM(Gastos!D2:D)'],                              // 63
    ['Ganancia que queda', '=B62-B63']                                                        // 64
  ];
  t.getRange(3, 1, filas.length, 2).setValues(filas.map(f => [f[0], '']));
  filas.forEach((f, i) => { if (f[1]) t.getRange(3 + i, 2).setFormula(fx_(f[1])); });
  ['B5:B7', 'B10:B17', 'B19', 'B21', 'B24:B28', 'B43', 'B47:B51', 'B55:B57', 'B60:B64'].forEach(r => t.getRange(r).setNumberFormat(MON));
  t.getRange('B20').setNumberFormat('0.0%');
  t.getRange('B38').setNumberFormat('dddd dd "de" mmmm');
  [3, 9, 23, 30, 38, 46, 54, 59].forEach(r => t.getRange(r, 1, 1, 2).setBackground(NAVYc).setFontColor(YELc).setFontWeight('bold'));
  [7, 17, 51, 57].forEach(r => t.getRange(r, 1, 1, 2).setFontWeight('bold'));
  t.getRange('A62:B62').setFontWeight('bold');
  t.getRange('A64:B64').setFontWeight('bold').setFontSize(13).setBackground('#FFF3C4');
  t.getRange('A19:B19').setFontWeight('bold').setFontSize(13).setBackground('#FFF3C4');
  t.setColumnWidth(1, 300); t.setColumnWidth(2, 200);
  const guia = [['Cómo usar:'],
    ['1. Arepas y chorizos de Papás: se anotan solos en la pestaña Papás cuando Leo envía el pedido. En Compras van bowls, domicilios y otros.'],
    ['2. Lo que pagas para que te traigan las arepas: Compras → tipo "Domicilio de insumos".'],
    ['3. Domicilio de un pedido al cliente: en Pedidos, columnas V (cobrado) y W (lo que pagaste).'],
    ['4. El costo por bowl se calcula solo (arepas × $1.000 + empaque del último paquete).'],
    ['5. Llena en Parámetros el costo por chorizo (celda amarilla).'],
    ['6. Cambia el estado a Confirmado / Entregado y marca Pagado. Cancelado no suma.'],
    ['7. Gastos de la casa (empleada, mercado...): los anota Sandra en su módulo, pestaña Plata. No son costos del negocio: se restan al final.'],
    ['8. Fusagasugá y La Calera: la venta se asigna a la vendedora (pestañas Vendedoras y Por vendedora).'],
    ['9. Cómo pagó cada cliente: en Pedidos, columnas AB a AE (Nequi, Daviplata, billetes, monedas). La columna AG dice si cuadra.'],
    ['10. Pagos a papá o mamá, bowls de mamá y domicilios para traer el pedido: Sandra los anota en su módulo, pestaña Plata.']];
  t.getRange(3, 4, guia.length, 1).setValues(guia);
  t.getRange('D3').setFontWeight('bold').setFontColor(NAVYc);
  t.setColumnWidth(4, 560);

  // Orden de pestañas
  [HOJAS.tablero, HOJAS.pedidos, 'Papás', 'Pagos a Papás', 'Compras', HOJAS.semanal, 'Por vendedora', 'Vendedoras', HOJAS.gastos, HOJAS.params].forEach((n, i) => {
    ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1);
  });
  ss.setActiveSheet(t);
  SpreadsheetApp.flush();
  Logger.log('Contabilidad actualizada.');
}

// Saldos de antes del sistema (dados por Leo el 18 dic 2026). Se puede ejecutar varias veces: no duplica.
function cargarSaldosIniciales() {
  const ss = libro_();
  const p = ss.getSheetByName(HOJAS.params);
  if (!(Number(p.getRange('B10').getValue()) > 0)) p.getRange('B10').setValue(93350);   // 121.400 dichos por Leo menos la ganancia del 18 dic, que ya está en Pedidos
  const pp = ss.getSheetByName('Papás');
  const n = Math.max(ultimaFilaReal_(pp) - 1, 0);
  const notas = n ? pp.getRange(2, 9, n, 1).getValues().map(r => String(r[0])) : [];
  if (notas.some(t => /^Saldo anterior/.test(t))) { Logger.log('Los saldos ya estaban.'); return; }
  const f = Utilities.parseDate('2026-12-17', ZONA, 'yyyy-MM-dd');
  const filas = [
    [f, f, '', 262000, '', 45730, '', '', 'Saldo anterior (antes del sistema)'],
    [f, f, '', '', '', 46000, '', '', 'Saldo anterior (antes del sistema)']
  ];
  const fila = ultimaFilaReal_(pp) + 1;
  pp.getRange(fila, 1, filas.length, 9).setValues(filas);
  pp.getRange(fila, 4, filas.length, 1).setNumberFormat('$#,##0');
  pp.getRange(fila, 6, filas.length, 1).setNumberFormat('$#,##0');
  Logger.log('Saldos cargados.');
}

// Pasa a la pestaña Papás las arepas y chorizos anotados en Compras (una fila por fecha) y los quita de Compras.
function moverComprasAPapas() {
  const ss = libro_();
  const c = ss.getSheetByName('Compras'), pp = ss.getSheetByName('Papás');
  const n = Math.max(c.getLastRow() - 1, 0);
  if (!n) return;
  const filas = c.getRange(2, 1, n, 5).getValues();   // Fecha, Tipo, Cantidad, Valor pagado, Valor total
  const porFecha = {}, borrar = [];
  filas.forEach((r, i) => {
    if ((r[1] === 'Arepas' || r[1] === 'Chorizos') && r[0] instanceof Date) {
      const k = Utilities.formatDate(r[0], ZONA, 'yyyy-MM-dd');
      const x = porFecha[k] || (porFecha[k] = { fecha: r[0], arepas: 0, debeP: 0, chorizos: 0, debeM: 0 });
      if (r[1] === 'Arepas') { x.arepas += Number(r[2]) || 0; x.debeP += Number(r[4]) || 0; }
      else { x.chorizos += Number(r[2]) || 0; x.debeM += Number(r[4]) || 0; }
      borrar.push(i + 2);
    }
  });
  Object.keys(porFecha).sort().forEach(k => {
    const x = porFecha[k], fila = ultimaFilaReal_(pp) + 1;
    pp.getRange(fila, 1, 1, 9).setValues([[x.fecha, x.fecha, x.arepas || '', x.debeP || '', x.chorizos || '', x.debeM || '', '', '', 'Pasado desde Compras']]);
  });
  borrar.reverse().forEach(f => c.deleteRow(f));
  Logger.log('Movidas ' + borrar.length + ' compras a Papás.');
}

// Borra movimientos de prueba (nota o detalle con "PRUEBA") en Pagos a Papás, Papás, Gastos y domicilios de prueba en Compras.
function borrarPruebasPlata() {
  const ss = libro_();
  const limpiar = (sh, cols, esPrueba) => {
    const n = ultimaFilaReal_(sh) - 1; if (n < 1) return 0;
    const v = sh.getRange(2, 1, n, cols).getValues(); let k = 0;
    for (let i = v.length - 1; i >= 0; i--) if (esPrueba(v[i])) { sh.deleteRow(i + 2); k++; }
    return k;
  };
  const t = (x) => /PRUEBA/.test(String(x));
  const k = limpiar(ss.getSheetByName('Pagos a Papás'), 4, r => t(r[3]))
    + limpiar(ss.getSheetByName('Papás'), 9, r => t(r[8]))
    + limpiar(ss.getSheetByName(HOJAS.gastos), 5, r => t(r[1]) || t(r[4]))
    + limpiar(ss.getSheetByName('Compras'), 4, r => r[1] === 'Domicilio de insumos' && Number(r[3]) === 4000 && r[0] instanceof Date
        && Utilities.formatDate(r[0], ZONA, 'yyyy-MM-dd') === '2026-12-18');
  Logger.log('Borradas ' + k + ' filas de prueba.');
}

// Borra solo los pedidos de prueba (ID que empieza por "PRUEBA"). No toca pedidos reales.
function borrarPruebas() {
  const ped = libro_().getSheetByName(HOJAS.pedidos);
  const ids = ped.getRange(2, 1, Math.max(ultimaFilaReal_(ped) - 1, 1), 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (/^PRUEBA/.test(String(ids[i][0]))) ped.deleteRow(i + 2);
}

// ===================== CIERRE DE 2026 =====================
// El 1 de enero de 2027 se empieza de cero: lo de 2026 queda archivado (pestañas "2026 ...", ocultas)
// y Pedidos, Papás, Pagos a Papás, Compras y Gastos quedan vacías. Lo que quede sin pagar a papá o a mamá
// pasa como "Saldo anterior (pendiente de 2026)". Se hace solo con el primer uso de un módulo desde el 1 de enero.
const INICIO_2027 = '2027-01-01';

function cierreSiToca_() {
  try {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('CIERRE_2026')) return;
    if (Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd') < INICIO_2027) return;
    cerrarAno2026_();
  } catch (err) { Logger.log('Cierre 2026 no se pudo hacer: ' + err); }
}

function resumenCierre2026_(ss) {
  const pp = ss.getSheetByName('Papás'), ped = ss.getSheetByName(HOJAS.pedidos);
  const n = Math.max(ultimaFilaReal_(ped) - 1, 0);
  const filas = n ? ped.getRange(2, 1, n, 19).getValues() : [];
  const ini = Utilities.parseDate(INICIO_2027, ZONA, 'yyyy-MM-dd');
  const de2026 = filas.filter(r => !(r[2] instanceof Date) || r[2] < ini);
  const sinPagar = de2026.filter(r => r[18] !== true && r[17] !== 'Cancelado');
  return {
    papa: Number(pp.getRange('L4').getValue()) || 0,
    mama: Number(pp.getRange('M4').getValue()) || 0,
    pedidos2026: de2026.length,
    pedidos2027: filas.length - de2026.length,
    sinPagar: sinPagar.map(r => r[3] + ' (' + r[0] + ')')
  };
}

// Ejecutar a mano antes del 1 de enero para ver qué haría el cierre. No cambia nada.
function simularCierre2026() {
  Logger.log(JSON.stringify(resumenCierre2026_(libro_()), null, 1));
}

function cerrarAno2026_() {
  const ss = libro_(), props = PropertiesService.getScriptProperties();
  const r = resumenCierre2026_(ss);
  // 1. Archivar una copia en valores de cada pestaña
  ['Tablero', HOJAS.semanal, HOJAS.pedidos, 'Papás', 'Pagos a Papás', 'Compras', HOJAS.gastos, 'Por vendedora'].forEach(nom => {
    const sh = ss.getSheetByName(nom); if (!sh || ss.getSheetByName('2026 ' + nom)) return;
    const cp = sh.copyTo(ss).setName('2026 ' + nom);
    const rg = cp.getDataRange();
    rg.clearDataValidations();
    rg.setValues(rg.getValues());
    cp.hideSheet();
  });
  SpreadsheetApp.flush();
  // 2. Pedidos: quedan solo los de entrega en 2027 o después
  const ped = ss.getSheetByName(HOJAS.pedidos), ini = Utilities.parseDate(INICIO_2027, ZONA, 'yyyy-MM-dd');
  const n = Math.max(ultimaFilaReal_(ped) - 1, 0);
  if (n) {
    const ent = ped.getRange(2, 3, n, 1).getValues();
    for (let i = n - 1; i >= 0; i--) if (!(ent[i][0] instanceof Date) || ent[i][0] < ini) ped.deleteRow(i + 2);
  }
  // 3. Papás, Pagos a Papás, Compras y Gastos en blanco (sin tocar encabezados ni fórmulas)
  const limpiar = (nom, cols) => { const sh = ss.getSheetByName(nom); if (sh && sh.getMaxRows() > 1) sh.getRange(2, 1, sh.getMaxRows() - 1, cols).clearContent(); };
  limpiar('Papás', 9); limpiar('Pagos a Papás', 4); limpiar('Compras', 4); limpiar(HOJAS.gastos, 5);
  if (r.papa > 0 || r.mama > 0) {
    const f = Utilities.parseDate('2026-12-31', ZONA, 'yyyy-MM-dd');
    ss.getSheetByName('Papás').getRange(2, 1, 1, 9).setValues([[f, f, '', r.papa > 0 ? r.papa : '', '', r.mama > 0 ? r.mama : '', '', '', 'Saldo anterior (pendiente de 2026)']]);
  }
  // 4. Ganancia acumulada desde cero
  ss.getSheetByName(HOJAS.params).getRange('B10').setValue(0);
  ss.getSheetByName(HOJAS.params).getRange('A10').setValue('Ganancia antes del sistema');
  props.setProperty('CIERRE_2026', new Date().toISOString() + ' ' + JSON.stringify(r));
  Logger.log('Cierre 2026 hecho: ' + JSON.stringify(r));
}
