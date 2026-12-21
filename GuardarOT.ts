// Script de Office: GuardarOT  (Bechtel Yanacocha WTP)
// Lo llama el flujo de Power Automate "APP OT". Recibe los datos de la app (texto JSON)
// y la ruta del PDF guardado en OneDrive.
// La primera vez crea solo las hojas y tablas: OT, REPUESTOS, NO_PRODUCTIVO y TURNOS.
// Si el ID ya existe, actualiza esa fila (no duplica).

function main(workbook: ExcelScript.Workbook, datos: string, rutaPdf: string): string {
  const d = JSON.parse(datos) as { [k: string]: unknown };
  const accion = String(d.accion || 'ot');
  // Todas las respuestas son JSON: el flujo se las devuelve tal cual a la app y al tablero web
  if (accion === 'datos') return leerDatos(workbook);
  if (accion === 'dashboard') { crearDashboard(workbook, true); return '{"ok":true,"dashboard":true}'; } // para rehacerlo a mano
  if (['ot', 'indirecto', 'turno'].indexOf(accion) < 0) return '{"ok":true,"ignorado":"' + accion + '"}'; // otras acciones no escriben nada

  const OT: string[][] = [
    ['ID', 'id'], ['FECHA REGISTRO', 'registro'], ['N° OT', 'ot'], ['TRABAJO REALIZADO', 'trabajo'], ['ESTADO OT', 'estado'],
    ['EQUIPO', 'equipo'], ['N° BIEN', 'bien'], ['TIPO MANTTO', 'tipo'], ['FRENTE', 'frente'],
    ['HOROMETRO/KM', 'horometro'], ['UNIDAD', 'unidad'], ['FECHA INICIO', 'fecha_inicio'], ['HORA INICIO', 'hora_inicio'],
    ['FECHA TERMINO', 'fecha_termino'], ['HORA FINAL', 'hora_final'], ['DURACION (H)', 'duracion_h'],
    ['FALLA', 'falla'], ['CAUSA', 'causa'], ['DESCRIPCION', 'descripcion'], ['TRABAJADORES', 'trabajadores'],
    ['N° TRABAJADORES', 'n_trabajadores'], ['SUPERVISOR', 'supervisor'], ['MATERIALES', 'materiales'],
    ['COSTO MATERIALES', 'costo_materiales'], ['OBSERVACIONES', 'observaciones'], ['ESTADO EQUIPO', 'estado_equipo'],
    ['COD MECANICO', 'cod_mecanico'], ['TURNO', 'turno'], ['EVENTO', 'evento'], ['AFECTA OPERACION', 'afecta_operacion'],
    ['CLASIF KPI', 'clasif_kpi'], ['SISTEMA', 'sistema'], ['COMPONENTE', 'componente'], ['MODO FALLA', 'modo_falla'],
    ['CAUSA RAIZ', 'causa_raiz'], ['INICIO PARADA', 'inicio_parada'], ['FIN PARADA', 'fin_parada'],
    ['HORAS PARADA', 'horas_parada'], ['HORAS HOMBRE', 'horas_hombre'], ['GENERA BACKLOG', 'backlog'],
    ['DESCRIPCION BACKLOG', 'backlog_desc'], ['HH BACKLOG', 'backlog_hh'], ['PRIORIDAD', 'prioridad'],
    ['ORIGEN BACKLOG', 'origen_backlog'], ['N° FOTOS', 'n_fotos'], ['ARCHIVO', 'archivo'], ['PDF', 'pdf']
  ];
  const REP: string[][] = [['ID OT', 'id'], ['FECHA', 'fecha'], ['N° BIEN', 'bien'], ['DESCRIPCION', 'descripcion'],
    ['UNIDAD', 'unidad'], ['CANTIDAD', 'cantidad'], ['N° PARTE', 'n_parte'], ['PRECIO', 'precio'], ['COSTO', 'costo']];
  const IND: string[][] = [['ID', 'id'], ['FECHA REGISTRO', 'registro'], ['FECHA', 'fecha'], ['TRABAJADOR', 'trabajador'],
    ['TIPO', 'tipo'], ['HORA INICIO', 'hora_inicio'], ['HORA FIN', 'hora_fin'], ['HORAS', 'horas'], ['DETALLE', 'detalle']];
  const TUR: string[][] = [['ID', 'id'], ['FECHA REGISTRO', 'registro'], ['FECHA', 'fecha'], ['TRABAJADOR', 'trabajador'],
    ['INICIO', 'inicio'], ['HORAS TURNO', 'horas_turno']];

  // Fecha de registro en hora de Perú (UTC-5)
  const fechaPeru = (iso: string): string => {
    const t = iso ? new Date(iso) : new Date();
    const p = new Date(t.getTime() - 5 * 3600 * 1000);
    const z = (n: number) => (n < 10 ? '0' : '') + n;
    return z(p.getUTCDate()) + '/' + z(p.getUTCMonth() + 1) + '/' + p.getUTCFullYear() + ' ' + z(p.getUTCHours()) + ':' + z(p.getUTCMinutes());
  };
  // 'AAAA-MM-DD' → número de fecha de Excel (así el dashboard puede filtrar por fechas)
  const fechaExcel = (f: string): string | number => {
    const m = f.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) return f;
    return Math.round((Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000);
  };
  const val = (v: unknown): string | number | boolean => {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number' || typeof v === 'boolean') return v;
    // una línea por OT: los saltos de línea se guardan como " / " para que la fila no crezca
    return String(v).replace(/\s*\r?\n+\s*/g, ' / ').trim();
  };

  // Crea la hoja y la tabla si todavía no existen
  const tabla = (hoja: string, nombre: string, cols: string[][]): ExcelScript.Table => {
    let t = workbook.getTable(nombre);
    if (t) return t;
    let s = workbook.getWorksheet(hoja);
    if (!s) s = workbook.addWorksheet(hoja);
    const enc = s.getRangeByIndexes(0, 0, 1, cols.length);
    enc.setValues([cols.map(c => c[0])]);
    t = s.addTable(enc, true);
    t.setName(nombre);
    enc.getFormat().getFont().setBold(true);
    return t;
  };
  // Orden visual: una fila por registro, sin ajuste de texto, altura fija y anchos legibles
  const ordenar = (t: ExcelScript.Table, cols: string[][]) => {
    const r = t.getRange();
    r.getFormat().setWrapText(false);
    r.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
    r.getFormat().setRowHeight(16);
    const anchos: { [k: string]: number } = { trabajo: 230, descripcion: 260, falla: 170, causa: 170, materiales: 200, observaciones: 200,
      trabajadores: 200, supervisor: 170, equipo: 140, registro: 105, archivo: 220, pdf: 260, id: 125, backlog_desc: 200, detalle: 200, trabajador: 200 };
    cols.forEach((c, k) => {
      const col = t.getColumn(k + 1).getRange();
      col.getFormat().setColumnWidth(anchos[c[1]] || 85);
    });
  };
  // Escribe la fila: si el ID existe la reemplaza, si no la agrega
  const guardar = (t: ExcelScript.Table, fila: (string | number | boolean)[], colPdf: number) => {
    const n = t.getRowCount();
    if (n > 0) {
      const ids = t.getColumn(1).getRangeBetweenHeaderAndTotal().getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === String(fila[0])) {
          const r = t.getRangeBetweenHeaderAndTotal().getRow(i);
          if (colPdf >= 0 && !fila[colPdf]) fila[colPdf] = r.getValues()[0][colPdf] as string; // conserva el PDF anterior
          r.setValues([fila]);
          return;
        }
      }
    }
    t.addRow(-1, fila);
  };

  if (accion === 'indirecto' || accion === 'turno') {
    const cols = accion === 'indirecto' ? IND : TUR;
    const t = accion === 'indirecto' ? tabla('NO_PRODUCTIVO', 'tblIndirectos', IND) : tabla('TURNOS', 'tblTurnos', TUR);
    guardar(t, cols.map(c => c[1] === 'registro' ? fechaPeru(String(d.registro || '')) : val(d[c[1]])), -1);
    ordenar(t, cols);
    return '{"ok":true}';
  }

  // --- OT ---
  const tO = tabla('OT', 'tblOT', OT);
  const fila = OT.map(c => {
    if (c[1] === 'registro') return fechaPeru(String(d.registro || ''));
    if (c[1] === 'pdf') return rutaPdf || '';
    if (c[1] === 'ot') return d.ot ? val(d.ot) : 'SIN ASIGNAR';
    if (c[1] === 'fecha_inicio' || c[1] === 'fecha_termino') return fechaExcel(String(d[c[1]] || ''));
    return val(d[c[1]]);
  });
  guardar(tO, fila, OT.length - 1);
  ordenar(tO, OT);
  ['FECHA INICIO', 'FECHA TERMINO'].forEach(h => { const c = tO.getColumnByName(h); if (c) c.getRangeBetweenHeaderAndTotal().setNumberFormat('dd/mm/yyyy'); });
  // el dashboard nunca debe impedir que se guarde la OT
  if (!workbook.getWorksheet('DASHBOARD')) {
    try { crearDashboard(workbook, false); } catch (e) { const w = workbook.getWorksheet('DASHBOARD'); if (w) w.delete(); }
  }

  // --- REPUESTOS: borra los de esta OT y los vuelve a escribir ---
  const tR = tabla('REPUESTOS', 'tblRepuestos', REP);
  if (tR.getRowCount() > 0) {
    const ids = tR.getColumn(1).getRangeBetweenHeaderAndTotal().getValues();
    for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(d.id)) tR.deleteRowsAt(i, 1);
  }
  const reps = (d.repuestos || []) as { [k: string]: unknown }[];
  for (const r of reps) {
    tR.addRow(-1, REP.map(c => c[1] === 'id' ? val(d.id) : c[1] === 'fecha' ? val(d.fecha_inicio) : c[1] === 'bien' ? val(d.bien) : val(r[c[1]])));
  }
  ordenar(tR, REP);
  return '{"ok":true}';
}


// ======================= DASHBOARD (se crea una sola vez; las fórmulas se actualizan solas con cada OT) =======================
function crearDashboard(workbook: ExcelScript.Workbook, rehacer: boolean) {
  const t = workbook.getTable('tblOT');
  if (!t) return;
  let ws = workbook.getWorksheet('DASHBOARD');
  if (ws && rehacer) { ws.delete(); ws = undefined; }
  if (ws) return;
  ['fIni', 'fDim', 'Filtro', 'FiltroP', 'esCorr', 'esFalla', 'hPar', 'nDias'].forEach(n => { const it = workbook.getNamedItem(n); if (it) it.delete(); });
  ws = workbook.addWorksheet('DASHBOARD');
  ws.setPosition(0);
  ws.setShowGridlines(false);
  const W = ws;
  // ---------- paleta ----------
  const NAVY = '#0F2A3F', AZUL = '#1F4E79', AZUL2 = '#2E75B6', TEAL = '#0F7B6C', NAR = '#C55A11', AMB = '#B7791F', VERDE = '#2E7D32', ROJO = '#C62828';
  const FONDO = '#EEF2F6', BLANCO = '#FFFFFF', GRIS = '#5F6B73', LINEA = '#D5DCE3', AMA = '#FFF2CC';
  const C_PREV = '#257DE0', C_CORR = '#F47230', C_ENG = '#00A888', C_INS = '#E0A100', C_OTR = '#9AA6B0';
  // ---------- ayudas ----------
  const R = (a: string) => W.getRange(a);
  const f = (a: string, v: string) => R(a).setFormula(v);
  const fuente = (a: string, size: number, bold: boolean, color: string) => { const ft = R(a).getFormat().getFont(); ft.setSize(size); ft.setBold(bold); ft.setColor(color); ft.setName('Arial'); };
  const txt = (a: string, v: string, size: number, bold: boolean, color: string) => { R(a).setValue(v); fuente(a, size, bold, color); };
  const fill = (a: string, c: string) => R(a).getFormat().getFill().setColor(c);
  const alto = (fila: number, h: number) => R(fila + ':' + fila).getFormat().setRowHeight(h);
  const borde = (a: string, idx: ExcelScript.BorderIndex, color: string, grueso: boolean) => {
    const b = R(a).getFormat().getRangeBorder(idx); b.setStyle(ExcelScript.BorderLineStyle.continuous); b.setColor(color);
    b.setWeight(grueso ? ExcelScript.BorderWeight.thick : ExcelScript.BorderWeight.thin);
  };
  const regla = (a: string, formula: string, colorFill: string, colorFont: string) => {
    try {
      const cf = R(a).addConditionalFormat(ExcelScript.ConditionalFormatType.custom).getCustom();
      cf.getRule().setFormula(formula);
      if (colorFill) cf.getFormat().getFill().setColor(colorFill);
      if (colorFont) cf.getFormat().getFont().setColor(colorFont);
    } catch (e) { /* formato opcional */ }
  };
  const barras = (a: string, color: string) => {
    try { const db = R(a).addConditionalFormat(ExcelScript.ConditionalFormatType.dataBar).getDataBar(); db.getPositiveFormat().setFillColor(color); db.getPositiveFormat().setGradientFill(false); } catch (e) { /* opcional */ }
  };
  const titulo = (fila: number, t1: string, t2: string) => {
    txt('B' + fila, t1, 13, true, NAVY); borde('B' + fila + ':P' + fila, ExcelScript.BorderIndex.edgeBottom, AZUL2, false);
    if (t2) txt('B' + (fila + 1), t2, 8, false, GRIS);
    alto(fila, 22);
  };

  // ---------- lienzo ----------
  R('A1:Q115').getFormat().getFill().setColor(FONDO);
  R('A:AZ').getFormat().getFont().setName('Arial');
  R('A:A').getFormat().setColumnWidth(14);
  R('B:B').getFormat().setColumnWidth(72);
  R('C:C').getFormat().setColumnWidth(150);
  R('D:P').getFormat().setColumnWidth(62);
  R('Q:Q').getFormat().setColumnWidth(14);

  // ---------- encabezado ----------
  fill('B2:P4', NAVY);
  txt('B2', 'DASHBOARD DE MANTENIMIENTO', 20, true, BLANCO);
  txt('B3', 'Yanacocha WTP · Equipos BEO · Se actualiza solo con cada OT que llega desde la app', 9, false, '#BFD3E6');
  txt('N2', 'ACTUALIZADO', 8, true, '#BFD3E6');
  f('N3', '=NOW()'); R('N3').setNumberFormat('dd/mm/yyyy hh:mm'); fuente('N3', 10, true, BLANCO);
  alto(1, 8); alto(2, 32); alto(3, 18); alto(4, 8); alto(5, 10);

  // ---------- filtros ----------
  [['B6', 'DESDE'], ['C6', 'HASTA'], ['D6', 'FRENTE'], ['F6', 'TURNO'], ['G6', 'TIPO DE EQUIPO'], ['J6', 'FLOTA'], ['K6', 'H / DÍA'], ['L6', 'META DM']].forEach(x => txt(x[0], x[1], 8, true, GRIS));
  R('D7:E7').merge(false); R('G7:I7').merge(false);
  f('B7', '=TODAY()-29'); f('C7', '=TODAY()');
  R('D7').setValue('TODOS'); R('F7').setValue('TODOS'); R('G7').setValue('TODOS');
  R('J7').setValue(444); R('K7').setValue(10); R('L7').setValue(0.85);
  R('B7:C7').setNumberFormat('dd/mm/yyyy'); R('L7').setNumberFormat('0%');
  fill('B7:L7', AMA); fuente('B7:L7', 10, true, NAVY);
  R('B7:L7').getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  ['B7', 'C7', 'D7:E7', 'F7', 'G7:I7', 'J7', 'K7', 'L7'].forEach(a => { borde(a, ExcelScript.BorderIndex.edgeLeft, FONDO, true); borde(a, ExcelScript.BorderIndex.edgeRight, FONDO, true); });
  txt('M7', '← Celdas amarillas: cámbialas para filtrar', 8, false, GRIS);
  alto(6, 14); alto(7, 22); alto(8, 10);
  // listas de los filtros (columnas ocultas)
  f('AX1', '="TODOS"'); f('AX2', '=SORT(UNIQUE(FILTER(tblOT[FRENTE],tblOT[FRENTE]<>"","")))');
  R('AY1:AY3').setValues([['TODOS'], ['DIA'], ['NOCHE']]);
  f('AZ1', '="TODOS"'); f('AZ2', '=SORT(UNIQUE(FILTER(tblOT[EQUIPO],tblOT[EQUIPO]<>"","")))');
  R('D7').getDataValidation().setRule({ list: { inCellDropDown: true, source: '=$AX$1:$AX$60' } });
  R('F7').getDataValidation().setRule({ list: { inCellDropDown: true, source: '=$AY$1:$AY$3' } });
  R('G7').getDataValidation().setRule({ list: { inCellDropDown: true, source: '=$AZ$1:$AZ$200' } });

  // ---------- nombres ----------
  workbook.addNamedItem('fIni', '=IF(ISNUMBER(tblOT[FECHA INICIO]),tblOT[FECHA INICIO],IFERROR(DATEVALUE(tblOT[FECHA INICIO]),0))');
  workbook.addNamedItem('fDim', '=IF(DASHBOARD!$D$7="TODOS",1,tblOT[FRENTE]=DASHBOARD!$D$7)*IF(DASHBOARD!$F$7="TODOS",1,LEFT(tblOT[TURNO],1)=LEFT(DASHBOARD!$F$7,1))*IF(DASHBOARD!$G$7="TODOS",1,tblOT[EQUIPO]=DASHBOARD!$G$7)');
  workbook.addNamedItem('Filtro', '=(fIni>=DASHBOARD!$B$7)*(fIni<=DASHBOARD!$C$7)*fDim');
  workbook.addNamedItem('FiltroP', '=(fIni>=2*DASHBOARD!$B$7-DASHBOARD!$C$7-1)*(fIni<DASHBOARD!$B$7)*fDim');
  workbook.addNamedItem('nDias', '=DASHBOARD!$C$7-DASHBOARD!$B$7+1');
  workbook.addNamedItem('esCorr', '=ISNUMBER(SEARCH("CORRECTIVO",tblOT[TIPO MANTTO]))+ISNUMBER(SEARCH("DAÑO",tblOT[TIPO MANTTO]))');
  workbook.addNamedItem('esFalla', '=(tblOT[CLASIF KPI]="FALLA")*1');
  workbook.addNamedItem('hPar', '=(tblOT[AFECTA OPERACION]="SI")*IFERROR(--tblOT[HORAS PARADA],0)');
  const NUM = (col: string) => 'IFERROR(--tblOT[' + col + '],0)';

  // ---------- cálculos (ocultos): AR = periodo actual, AS = periodo anterior ----------
  const calc: string[][] = [
    ['OT', '=SUM({F})'],
    ['CORRECTIVOS', '=SUM({F}*(esCorr>0))'],
    ['HH', '=SUM({F}*' + NUM('HORAS HOMBRE') + ')'],
    ['H PARADA', '=SUM({F}*hPar)'],
    ['FALLAS', '=SUM({F}*esFalla)'],
    ['H PARADA FALLAS', '=SUM({F}*esFalla*hPar)'],
    ['MTTR', '=IFERROR({c}8/{c}7,0)'],
    ['DM', '=IFERROR(1-{c}6/($J$7*$K$7*nDias),0)'],
    ['MTBF', '=IF({c}7=0,0,($J$7*$K$7*nDias-{c}6)/{c}7)'],
    ['% PROGRAMADO', '=IFERROR(1-{c}4/{c}3,0)'],
    ['BACKLOG', '=SUM({F}*(tblOT[GENERA BACKLOG]="SI"))'],
    ['INOPERATIVOS', '=SUM({F}*(tblOT[ESTADO EQUIPO]="INOPERATIVO"))']];
  txt('AQ2', 'INDICADOR', 8, true, GRIS); txt('AR2', 'ACTUAL', 8, true, GRIS); txt('AS2', 'ANTERIOR', 8, true, GRIS);
  calc.forEach((k, i) => {
    const fila = 3 + i; R('AQ' + fila).setValue(k[0]);
    f('AR' + fila, k[1].split('{F}').join('Filtro').split('{c}').join('AR'));
    f('AS' + fila, k[1].split('{F}').join('FiltroP').split('{c}').join('AS'));
  });
  const delta = (fila: number, buenoSube: boolean) => '=IF(AS' + fila + '=0,"Sin dato del periodo anterior",IF(AR' + fila + '>=AS' + fila + ',"▲ ","▼ ")&TEXT(ABS(AR' + fila + '/AS' + fila + '-1),"0%")&" vs. periodo anterior")';

  // ---------- tarjetas de indicadores ----------
  const tarjeta = (cols: string, fila: number, etiqueta: string, valor: string, formato: string, sub: string, color: string) => {
    const [a, b] = cols.split(':');
    const r1 = a + fila + ':' + b + fila, r2 = a + (fila + 1) + ':' + b + (fila + 1), r3 = a + (fila + 2) + ':' + b + (fila + 2);
    [r1, r2, r3].forEach(x => { R(x).merge(false); R(x).getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.left); R(x).getFormat().setIndentLevel(1); });
    const todo = a + fila + ':' + b + (fila + 2);
    fill(todo, color);
    borde(todo, ExcelScript.BorderIndex.edgeLeft, FONDO, true); borde(todo, ExcelScript.BorderIndex.edgeRight, FONDO, true);
    txt(a + fila, etiqueta, 9, true, '#D6E6F5');
    f(a + (fila + 1), valor); R(a + (fila + 1)).setNumberFormat(formato); fuente(a + (fila + 1), 26, true, BLANCO);
    f(a + (fila + 2), sub); fuente(a + (fila + 2), 8, false, '#E3EEF8');
    R(a + (fila + 2)).getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.top);
    return todo;
  };
  const tDM = tarjeta('B:D', 9, 'DISPONIBILIDAD MECÁNICA', '=AR10', '0.0%', '="Meta "&TEXT($L$7,"0%")&" · "&TEXT(AR6,"0.0")&" h de parada en operación"', AZUL);
  tarjeta('E:H', 9, 'MTBF', '=AR11', '#,##0" h"', '="Tiempo medio entre fallas · "&AR7&" fallas"', AZUL);
  tarjeta('I:L', 9, 'MTTR', '=AR9', '0.0" h"', '="Tiempo medio para reparar · antes "&TEXT(AS9,"0.0")&" h"', AZUL);
  const tPR = tarjeta('M:P', 9, '% PROGRAMADO', '=AR12', '0%', '="Meta 60% · "&IF(AS3=0,"sin periodo anterior",IF(AR12>=AS12,"▲ ","▼ ")&TEXT(ABS(AR12-AS12)*100,"0")&" pts vs. anterior")', TEAL);
  tarjeta('B:D', 13, 'OT EJECUTADAS', '=AR3', '#,##0', delta(3, true), AZUL2);
  tarjeta('E:H', 13, 'CORRECTIVOS', '=AR4', '#,##0', delta(4, false), NAR);
  tarjeta('I:L', 13, 'HORAS HOMBRE', '=AR5', '#,##0', '=TEXT(AR5/nDias,"0.0")&" HH por día · "&TEXT(AR3,"0")&" OT"', AZUL2);
  tarjeta('M:P', 13, 'BACKLOG GENERADO', '=AR13', '#,##0', '=AR14&" OT cerraron con el equipo INOPERATIVO"', AMB);
  regla(tDM, '=$AR$10>=$L$7', VERDE, '');
  regla(tDM, '=AND($AR$3>0,$AR$10<$L$7)', ROJO, '');
  regla(tPR, '=$AR$12<0.6', NAR, '');
  [9, 13].forEach(x => { alto(x, 20); alto(x + 1, 40); alto(x + 2, 24); });
  alto(12, 8);

  // ---------- lo que hay que decidir ----------
  titulo(17, 'LO QUE HAY QUE DECIDIR', '');
  const bad = 'LET(b,FILTER(tblOT[N° BIEN],Filtro*(esCorr>0),""),u,UNIQUE(b),c,BYROW(u,LAMBDA(x,SUM(--(b=x)))),IF(INDEX(u,1)="","",INDEX(SORTBY(u,c,-1),1)&" con "&MAX(c)&" correctivos"))';
  const sis = 'LET(s,FILTER(tblOT[SISTEMA],Filtro*(esCorr>0)*(tblOT[SISTEMA]<>""),""),u,UNIQUE(s),c,BYROW(u,LAMBDA(x,SUM(--(s=x)))),IF(INDEX(u,1)="","",INDEX(SORTBY(u,c,-1),1)&" ("&MAX(c)&" correctivos)"))';
  const ins = [
    '=IF(AR4=0,"✔  Sin correctivos en el periodo.","🛠  Equipo crítico: "&IFERROR(' + bad + ',"—")&". Revisar con el proveedor cambio de equipo o mantenimiento mayor.")',
    '=IF(AR4=0,"","⚙  Sistema que más falla: "&IFERROR(' + sis + ',"—")&". Enfocar inspecciones y stock de repuestos en ese sistema.")',
    '=IF(AR3=0,"Sin OT en el periodo elegido.","📅  "&TEXT(AR12,"0%")&" de las OT fueron programadas. "&IF(AR12>=0.6,"Buen nivel: mantener el cumplimiento del programa de PM y engrases.","Más correctivo que lo deseable: revisar el cumplimiento del programa de PM y engrases."))',
    '=IF(AR3=0,"","📉  Disponibilidad "&TEXT(AR10,"0.0%")&IF(AR10>=$L$7," (sobre la meta)."," (debajo de la meta de "&TEXT($L$7,"0%")&"): atacar primero los equipos críticos y las esperas de repuesto."))',
    '=IF(AR13+AR14=0,"📋  Sin backlog nuevo ni equipos inoperativos en el periodo.","📋  "&AR13&" backlog generados y "&AR14&" OT cerradas con el equipo INOPERATIVO: programarlos con su repuesto confirmado.")'];
  ins.forEach((x, i) => {
    const fila = 18 + i; R('B' + fila + ':P' + fila).merge(false); f('B' + fila, x);
    fill('B' + fila + ':P' + fila, BLANCO); fuente('B' + fila, 10, false, '#1F2A33'); R('B' + fila).getFormat().setIndentLevel(1);
    R('B' + fila).getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
    borde('B' + fila + ':P' + fila, ExcelScript.BorderIndex.edgeBottom, LINEA, false);
    alto(fila, 24);
  });
  regla('B18:P18', '=$AR$4>0', '#FDECEA', '');
  regla('B21:P21', '=AND($AR$3>0,$AR$10<$L$7)', '#FDECEA', '');

  // ---------- datos de gráficos (ocultos): primero valores de relleno para crear los gráficos ----------
  R('AA2:AD2').setValues([['SEMANA', 'PROGRAMADAS', 'CORRECTIVAS', '% PROGRAMADO']]);
  R('AF2:AG2').setValues([['TIPO', 'OT']]);
  R('AF3:AF7').setValues([['Preventivo'], ['Engrase'], ['Inspección'], ['Correctivo / daño'], ['Otros']]);
  R('AI2:AJ2').setValues([['SISTEMA', 'CORRECTIVOS']]); R('AL2:AM2').setValues([['EQUIPO', 'CORRECTIVOS']]);
  const relleno = (a: string, filas: number, cols: number, primeraTexto: boolean) => {
    const v: (string | number)[][] = [];
    for (let i = 0; i < filas; i++) { const r: (string | number)[] = []; for (let j = 0; j < cols; j++) r.push(primeraTexto && j === 0 ? '-' + (i + 1) : 1); v.push(r); }
    R(a).setValues(v);
  };
  relleno('AA3:AD14', 12, 4, true); relleno('AG3:AG7', 5, 1, false); relleno('AI3:AJ10', 8, 2, true); relleno('AL3:AM10', 8, 2, true);
  R('R:AZ').setColumnHidden(true);

  // ---------- gráficos ----------
  const estilo = (ch: ExcelScript.Chart, titulo: string, sub: string) => {
    try {
      ch.getTitle().setText(titulo);
      const ft = ch.getTitle().getFormat().getFont(); ft.setSize(12); ft.setBold(true); ft.setColor(NAVY); ft.setName('Arial');
      ch.getFormat().getFont().setName('Arial'); ch.getFormat().getFont().setColor(GRIS); ch.getFormat().getFont().setSize(9);
      ch.getFormat().getFill().setSolidColor(BLANCO);
      ch.getFormat().getBorder().setColor(LINEA);
      ch.getLegend().setPosition(ExcelScript.ChartLegendPosition.bottom);
    } catch (e) { /* estilo opcional */ }
  };
  const ejes = (ch: ExcelScript.Chart) => {
    try { ch.getAxes().getValueAxis().getMajorGridlines().getFormat().getLine().setColor('#E8ECF0'); } catch (e) { /* opcional */ }
    try { ch.getAxes().getValueAxis().getFormat().getLine().setColor(BLANCO); } catch (e) { /* opcional */ }
  };
  const serie = (ch: ExcelScript.Chart, i: number, nombre: string, valores: string, ejeX: string) => {
    let s = ch.getSeries()[i];
    if (!s) s = ch.addChartSeries(nombre);
    s.setName(nombre); s.setValues(R(valores)); s.setXAxisValues(R(ejeX));
    return s;
  };
  titulo(24, 'TENDENCIA Y MEZCLA', 'Tendencia de las últimas 12 semanas (hasta la fecha HASTA) y mezcla del periodo filtrado');
  // 1. OT por semana + % programado
  const c1 = W.addChart(ExcelScript.ChartType.columnStacked, R('AB3:AC14'), ExcelScript.ChartSeriesBy.columns);
  c1.setPosition('B26', 'H42');
  const s1 = [serie(c1, 0, 'Programadas', 'AB3:AB14', 'AA3:AA14'), serie(c1, 1, 'Correctivas', 'AC3:AC14', 'AA3:AA14')];
  s1.forEach(s => { try { s.setGapWidth(55); } catch (e) { /* opcional */ } });
  s1[0].getFormat().getFill().setSolidColor(C_PREV); s1[1].getFormat().getFill().setSolidColor(C_CORR);
  try {
    const l = c1.addChartSeries('% programado');
    l.setValues(R('AD3:AD14')); l.setXAxisValues(R('AA3:AA14'));
    l.setChartType(ExcelScript.ChartType.lineMarkers); l.setAxisGroup(ExcelScript.ChartAxisGroup.secondary);
    l.getFormat().getLine().setColor(TEAL);
    c1.getAxes().getChartAxis(ExcelScript.ChartAxisType.value, ExcelScript.ChartAxisGroup.secondary).setNumberFormat('0%');
    c1.getAxes().getChartAxis(ExcelScript.ChartAxisType.value, ExcelScript.ChartAxisGroup.secondary).setMaximum(1);
    c1.getAxes().getChartAxis(ExcelScript.ChartAxisType.value, ExcelScript.ChartAxisGroup.secondary).setMinimum(0);
  } catch (e) { /* la línea es opcional */ }
  estilo(c1, 'OT por semana', ''); ejes(c1);
  // 2. mezcla de mantenimiento
  const c2 = W.addChart(ExcelScript.ChartType.doughnut, R('AG3:AG7'), ExcelScript.ChartSeriesBy.columns);
  c2.setPosition('I26', 'P42');
  const s2 = serie(c2, 0, 'OT', 'AG3:AG7', 'AF3:AF7');
  try { s2.setDoughnutHoleSize(58); } catch (e) { /* opcional */ }
  try { const pts = s2.getPoints(); [C_PREV, C_ENG, C_INS, C_CORR, C_OTR].forEach((c, i) => { if (pts[i]) pts[i].getFormat().getFill().setSolidColor(c); }); } catch (e) { /* opcional */ }
  try { s2.setHasDataLabels(true); const dl = s2.getDataLabels(); dl.setShowValue(false); dl.setShowPercentage(true); dl.getFormat().getFont().setColor(BLANCO); dl.getFormat().getFont().setBold(true); } catch (e) { /* opcional */ }
  estilo(c2, 'Mezcla de mantenimiento (% de OT)', '');
  try { c2.getLegend().setPosition(ExcelScript.ChartLegendPosition.right); } catch (e) { /* opcional */ }

  titulo(44, '¿QUÉ FALLA MÁS?', 'Correctivos del periodo por sistema y por tipo de equipo');
  const barra = (rv: string, rx: string, arriba: string, abajo: string, tit: string, color: string) => {
    const ch = W.addChart(ExcelScript.ChartType.barClustered, R(rv), ExcelScript.ChartSeriesBy.columns);
    ch.setPosition(arriba, abajo);
    const s = serie(ch, 0, 'Correctivos', rv, rx); s.getFormat().getFill().setSolidColor(color);
    try { s.setGapWidth(45); } catch (e) { /* opcional */ }
    try { s.setHasDataLabels(true); s.getDataLabels().setShowValue(true); s.getDataLabels().getFormat().getFont().setColor(NAVY); s.getDataLabels().getFormat().getFont().setBold(true); } catch (e) { /* opcional */ }
    ch.getAxes().getCategoryAxis().setReversePlotOrder(true);
    estilo(ch, tit, ''); ejes(ch);
    try { ch.getLegend().setVisible(false); } catch (e) { /* opcional */ }
    try { ch.getAxes().getValueAxis().getMajorGridlines().setVisible(false); ch.getAxes().getValueAxis().setVisible(false); } catch (e) { /* opcional */ }
  };
  barra('AJ3:AJ10', 'AI3:AI10', 'B46', 'H62', 'Correctivos por sistema', C_CORR);
  barra('AM3:AM10', 'AL3:AL10', 'I46', 'P62', 'Correctivos por tipo de equipo', AZUL2);

  // ---------- ahora sí, las fórmulas reales de los gráficos ----------
  ['AA3:AD14', 'AG3:AG7', 'AI3:AJ10', 'AL3:AM10'].forEach(x => R(x).clear(ExcelScript.ClearApplyTo.contents));
  // tendencia: últimas 12 semanas hasta la fecha HASTA (lunes a domingo)
  f('AA3', '=LET(h,$C$7,l,h-WEEKDAY(h,3),w,SEQUENCE(12,1,l-77,7),t,BYROW(w,LAMBDA(x,SUM(fDim*(fIni>=x)*(fIni<x+7)))),c,BYROW(w,LAMBDA(x,SUM(fDim*(fIni>=x)*(fIni<x+7)*(esCorr>0)))),HSTACK(TEXT(w,"dd/mm"),t-c,c,IF(t=0,NA(),(t-c)/t)))');
  // mezcla por tipo
  f('AG3', '=SUM(Filtro*ISNUMBER(SEARCH("PREVENT",tblOT[TIPO MANTTO])))');
  f('AG4', '=SUM(Filtro*ISNUMBER(SEARCH("ENGRASE",tblOT[TIPO MANTTO])))');
  f('AG5', '=SUM(Filtro*ISNUMBER(SEARCH("INSPEC",tblOT[TIPO MANTTO])))');
  f('AG6', '=AR4');
  f('AG7', '=MAX(0,AR3-SUM(AG3:AG6))');
  // sistemas y tipos de equipo con más correctivos
  const top = (col: string) => '=LET(m,Filtro*(esCorr>0)*(tblOT[' + col + ']<>""),s,FILTER(tblOT[' + col + '],m,""),u,UNIQUE(s),c,BYROW(u,LAMBDA(x,SUM(--(s=x)))),IF(INDEX(u,1)="",{"Sin correctivos",0},TAKE(SORTBY(HSTACK(u,c),c,-1),8)))';
  f('AI3', top('SISTEMA'));
  f('AL3', top('EQUIPO'));

  // ---------- tablas ----------
  const cabecera = (fila: number, cab: string[]) => {
    const h = R('B' + fila).getResizedRange(0, cab.length - 1); h.setValues([cab]);
    const fr = 'B' + fila + ':P' + fila; fill(fr, NAVY); fuente(fr, 8, true, BLANCO);
    h.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center); alto(fila, 22);
  };
  const cuerpo = (desde: number, hasta: number) => {
    const fr = 'B' + desde + ':P' + hasta; fill(fr, BLANCO); fuente(fr, 9, false, '#1F2A33');
    for (let i = desde; i <= hasta; i++) { borde('B' + i + ':P' + i, ExcelScript.BorderIndex.edgeBottom, '#E8ECF0', false); alto(i, 19); }
  };
  // equipos críticos
  titulo(64, 'EQUIPOS CRÍTICOS (BAD ACTORS)', 'Los 10 equipos con más correctivos del periodo: candidatos a revisión con el proveedor');
  cabecera(66, ['N° BIEN', 'EQUIPO', 'CORRECTIVOS', 'H. PARADA', 'HH', 'ÚLTIMA', 'DM', 'SISTEMA QUE MÁS FALLA']);
  cuerpo(67, 76);
  f('B67', '=LET(m,Filtro*(esCorr>0),b,FILTER(tblOT[N° BIEN],m,""),e,FILTER(tblOT[EQUIPO],m,""),p,FILTER(hPar,m,0),h,FILTER(' + NUM('HORAS HOMBRE') + ',m,0),d,FILTER(fIni,m,0),s,FILTER(tblOT[SISTEMA],m,""),u,UNIQUE(b),c,BYROW(u,LAMBDA(x,SUM(--(b=x)))),IF(INDEX(u,1)="","Sin correctivos en el periodo",TAKE(SORTBY(HSTACK(u,BYROW(u,LAMBDA(x,INDEX(FILTER(e,b=x),1))),c,BYROW(u,LAMBDA(x,SUM((b=x)*p))),BYROW(u,LAMBDA(x,SUM((b=x)*h))),BYROW(u,LAMBDA(x,MAX((b=x)*d))),BYROW(u,LAMBDA(x,MAX(0,1-SUM((b=x)*p)/($K$7*nDias)))),BYROW(u,LAMBDA(x,LET(z,FILTER(s,(b=x)*(s<>""),"—"),q,UNIQUE(z),INDEX(SORTBY(q,BYROW(q,LAMBDA(y,SUM(--(z=y)))),-1),1))))),c,-1),10)))');
  R('B67:B76').getFormat().getFont().setBold(true);
  R('D67:F76').setNumberFormat('#,##0.0'); R('D67:D76').setNumberFormat('0');
  R('G67:G76').setNumberFormat('dd/mm/yy'); R('H67:H76').setNumberFormat('0%');
  R('D66:H76').getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  barras('D67:D76', C_CORR); barras('E67:E76', '#F2A65A');
  regla('H67:H76', '=AND(ISNUMBER($H67),$H67<$L$7)', '', ROJO);
  regla('H67:H76', '=AND(ISNUMBER($H67),$H67>=$L$7)', '', VERDE);

  // backlog
  titulo(78, 'BACKLOG GENERADO', 'Trabajos pendientes reportados en las OT del periodo (los 12 más recientes)');
  cabecera(80, ['N° BIEN', 'EQUIPO', 'FECHA', 'DÍAS', 'PRIORIDAD', 'TRABAJO PENDIENTE']);
  cuerpo(81, 92);
  f('B81', '=LET(m,Filtro*(tblOT[GENERA BACKLOG]="SI"),IF(SUM(m)=0,"Sin backlog generado en el periodo",TAKE(SORTBY(FILTER(HSTACK(tblOT[N° BIEN],tblOT[EQUIPO],fIni,TODAY()-fIni,tblOT[PRIORIDAD],tblOT[DESCRIPCION BACKLOG]),m),FILTER(fIni,m),-1),12)))');
  R('B81:B92').getFormat().getFont().setBold(true);
  R('D81:D92').setNumberFormat('dd/mm/yy'); R('E81:E92').setNumberFormat('0');
  R('D80:F92').getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  regla('F81:F92', '=$F81="ALTA"', '#FDECEA', ROJO);
  regla('F81:F92', '=$F81="MEDIA"', '#FFF3DC', AMB);
  regla('E81:E92', '=AND(ISNUMBER($E81),$E81>7)', '', ROJO);

  // últimas OT
  titulo(94, 'ÚLTIMAS OT REGISTRADAS', 'Lo más reciente que llegó desde la app (según frente, turno y equipo elegidos)');
  cabecera(96, ['N° BIEN', 'EQUIPO', 'FECHA', 'TIPO', 'HORAS', 'ESTADO', 'TRABAJO REALIZADO']);
  cuerpo(97, 106);
  f('B97', '=LET(m,fDim*(fIni>0),IF(SUM(m)=0,"Todavía no hay OT",TAKE(SORTBY(FILTER(HSTACK(tblOT[N° BIEN],tblOT[EQUIPO],fIni,tblOT[TIPO MANTTO],' + NUM('DURACION (H)') + ',tblOT[ESTADO EQUIPO],tblOT[TRABAJO REALIZADO]),m),FILTER(fIni+IFERROR(--tblOT[HORA INICIO],0),m),-1),10)))');
  R('B97:B106').getFormat().getFont().setBold(true);
  R('D97:D106').setNumberFormat('dd/mm/yy'); R('F97:F106').setNumberFormat('0.0');
  R('D96:G106').getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  regla('E97:E106', '=OR(ISNUMBER(SEARCH("CORRECT",$E97)),ISNUMBER(SEARCH("DAÑO",$E97)))', '', C_CORR);
  regla('G97:G106', '=$G97="INOPERATIVO"', '#FDECEA', ROJO);
  regla('G97:G106', '=$G97="OPERATIVO"', '', VERDE);

  txt('B108', 'DM = 1 − horas de parada en operación ÷ (flota × h/día × días). MTBF = horas disponibles ÷ fallas. MTTR = horas de parada por falla ÷ fallas. Flota, h/día y meta se editan en las celdas amarillas.', 8, false, GRIS);
  W.getRange('B7').select();
}

// ======================= LECTURA PARA EL TABLERO WEB (no modifica nada) =======================
function leerDatos(workbook: ExcelScript.Workbook): string {
  const leer = (nombre: string, quitar: string[]) => {
    const t = workbook.getTable(nombre);
    if (!t || t.getRowCount() === 0) return { h: [] as string[], r: [] as (string | number | boolean)[][] };
    const h = t.getHeaderRowRange().getValues()[0].map(x => String(x));
    const keep: number[] = [];
    h.forEach((x, i) => { if (quitar.indexOf(x) < 0) keep.push(i); });
    const r = t.getRangeBetweenHeaderAndTotal().getValues().filter(f => String(f[0]) !== '').map(f => keep.map(i => f[i]));
    return { h: keep.map(i => h[i]), r: r };
  };
  return JSON.stringify({ ok: true, ot: leer('tblOT', ['PDF', 'DESCRIPCION', 'OBSERVACIONES', 'MATERIALES', 'ARCHIVO']), ind: leer('tblIndirectos', []), tur: leer('tblTurnos', []), rep: leer('tblRepuestos', []) });
}
