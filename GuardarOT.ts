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
  if (accion === 'plantilla') { crearPlantilla(workbook, true); return '{"ok":true,"plantilla":true}'; }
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
  // el dashboard se crea solo a mano (accion 'dashboard'): así nunca frena el guardado de una OT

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
  workbook.getNames().forEach(n => { if (['fini', 'fdim', 'filtro', 'filtrop', 'escorr', 'esfalla', 'hpar', 'ndias'].indexOf(n.getName().toLowerCase()) >= 0) n.delete(); });
  workbook.getApplication().setCalculationMode(ExcelScript.CalculationMode.automatic); // en manual Excel rechaza los nombres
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
  // columnas auxiliares (ocultas) en vez de nombres definidos: Excel web rechazaba los nombres
  const AUX: { [k: string]: string } = { FiltroP: '$BC$3#', Filtro: '$BB$3#', fIni: '$BD$3#', fDim: '$BE$3#', nDias: '$BF$3', esCorr: '$BG$3#', esFalla: '$BH$3#', hPar: '$BI$3#' };
  const aux = (v: string) => v.replace(/\b(FiltroP|Filtro|fIni|fDim|nDias|esCorr|esFalla|hPar)\b/g, m => AUX[m]);
  const f = (a: string, v: string) => R(a).setFormula(aux(v));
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
  R('N2:P2').merge(false); R('N3:P3').merge(false);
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
  R('BB2:BI2').setValues([['FILTRO', 'FILTRO ANT', 'FECHA', 'DIMENSION', 'DIAS', 'ES CORR', 'ES FALLA', 'H PARADA']]);
  f('BD3', '=IF(ISNUMBER(tblOT[FECHA INICIO]),tblOT[FECHA INICIO],IFERROR(DATEVALUE(tblOT[FECHA INICIO]),0))');
  f('BE3', '=IF(DASHBOARD!$D$7="TODOS",1,tblOT[FRENTE]=DASHBOARD!$D$7)*IF(DASHBOARD!$F$7="TODOS",1,LEFT(tblOT[TURNO],1)=LEFT(DASHBOARD!$F$7,1))*IF(DASHBOARD!$G$7="TODOS",1,tblOT[EQUIPO]=DASHBOARD!$G$7)');
  f('BB3', '=(fIni>=DASHBOARD!$B$7)*(fIni<=DASHBOARD!$C$7)*fDim');
  f('BC3', '=(fIni>=2*DASHBOARD!$B$7-DASHBOARD!$C$7-1)*(fIni<DASHBOARD!$B$7)*fDim');
  f('BF3', '=DASHBOARD!$C$7-DASHBOARD!$B$7+1');
  f('BG3', '=ISNUMBER(SEARCH("CORRECTIVO",tblOT[TIPO MANTTO]))+ISNUMBER(SEARCH("DAÑO",tblOT[TIPO MANTTO]))');
  f('BH3', '=(tblOT[CLASIF KPI]="FALLA")*1');
  f('BI3', '=(tblOT[AFECTA OPERACION]="SI")*IFERROR(--tblOT[HORAS PARADA],0)');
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
  const bad = 'LET(b,FILTER(tblOT[N° BIEN],Filtro*(esCorr>0)*(tblOT[N° BIEN]<>""),""),u,UNIQUE(b),c,BYROW(u,LAMBDA(x,SUM(--(b=x)))),IF(INDEX(u,1)="","",INDEX(SORTBY(u,c,-1),1)&" con "&MAX(c)&" correctivos"))';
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
    ch.setPlotVisibleOnly(false);
    const s = ch.getSeries()[i];
    s.setName(nombre); s.setXAxisValues(R(ejeX));
    return s;
  };
  titulo(24, 'TENDENCIA Y MEZCLA', 'Tendencia de las últimas 12 semanas (hasta la fecha HASTA) y mezcla del periodo filtrado');
  // 1. OT por semana + % programado
  const c1 = W.addChart(ExcelScript.ChartType.columnStacked, R('AB2:AC14'), ExcelScript.ChartSeriesBy.columns);
  c1.setPosition('B26', 'H42');
  const s1 = [serie(c1, 0, 'Programadas', 'AB3:AB14', 'AA3:AA14'), serie(c1, 1, 'Correctivas', 'AC3:AC14', 'AA3:AA14')];
  s1.forEach(s => { try { s.setGapWidth(55); } catch (e) { /* opcional */ } });
  s1[0].getFormat().getFill().setSolidColor(C_PREV); s1[1].getFormat().getFill().setSolidColor(C_CORR);
  estilo(c1, 'OT por semana', ''); ejes(c1);
  // 2. mezcla de mantenimiento
  const c2 = W.addChart(ExcelScript.ChartType.doughnut, R('AG2:AG7'), ExcelScript.ChartSeriesBy.columns);
  c2.setPosition('I26', 'P42');
  const s2 = serie(c2, 0, 'OT', 'AG3:AG7', 'AF3:AF7');
  try { s2.setDoughnutHoleSize(58); } catch (e) { /* opcional */ }
  try { const pts = s2.getPoints(); [C_PREV, C_ENG, C_INS, C_CORR, C_OTR].forEach((c, i) => { if (pts[i]) pts[i].getFormat().getFill().setSolidColor(c); }); } catch (e) { /* opcional */ }
  try { s2.setHasDataLabels(false); } catch (e) { /* sin etiquetas: la leyenda basta */ }
  estilo(c2, 'Mezcla de mantenimiento (% de OT)', '');
  try { c2.getLegend().setPosition(ExcelScript.ChartLegendPosition.right); } catch (e) { /* opcional */ }

  titulo(44, '¿QUÉ FALLA MÁS?', 'Correctivos del periodo por sistema y por tipo de equipo');
  const barra = (rv: string, rx: string, arriba: string, abajo: string, tit: string, color: string) => {
    const ch = W.addChart(ExcelScript.ChartType.barClustered, R(rv.replace(/3:/, '2:')), ExcelScript.ChartSeriesBy.columns);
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
  f('B67', '=LET(m,Filtro*(esCorr>0)*(tblOT[N° BIEN]<>""),b,FILTER(tblOT[N° BIEN],m,""),e,FILTER(tblOT[EQUIPO],m,""),p,FILTER(hPar,m,0),h,FILTER(' + NUM('HORAS HOMBRE') + ',m,0),d,FILTER(fIni,m,0),s,FILTER(tblOT[SISTEMA],m,""),u,UNIQUE(b),c,BYROW(u,LAMBDA(x,SUM(--(b=x)))),IF(INDEX(u,1)="","Sin correctivos en el periodo",TAKE(SORTBY(HSTACK(u,BYROW(u,LAMBDA(x,INDEX(FILTER(e,b=x),1))),c,BYROW(u,LAMBDA(x,SUM((b=x)*p))),BYROW(u,LAMBDA(x,SUM((b=x)*h))),BYROW(u,LAMBDA(x,MAX((b=x)*d))),BYROW(u,LAMBDA(x,IF(SUM((b=x)*p)=0,"—",MAX(0,1-SUM((b=x)*p)/($K$7*nDias))))),BYROW(u,LAMBDA(x,LET(z,FILTER(s,(b=x)*(s<>""),"—"),q,UNIQUE(z),INDEX(SORTBY(q,BYROW(q,LAMBDA(y,SUM(--(z=y)))),-1),1))))),c,-1),10)))');
  R('B67:B76').getFormat().getFont().setBold(true);
  R('D67:F76').setNumberFormat('#,##0.0'); R('D67:D76').setNumberFormat('0');
  R('G67:G76').setNumberFormat('dd/mm/yy'); R('H67:H76').setNumberFormat('0%');
  R('D66:H76').getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  barras('D67:D76', C_CORR); R('E67:F76').setNumberFormat('#,##0.0;-#,##0.0;"—"');
  regla('H67:H76', '=AND(ISNUMBER($H67),$H67<$L$7)', '', ROJO);
  regla('H67:H76', '=AND(ISNUMBER($H67),$H67>=$L$7)', '', VERDE);

  // backlog
  titulo(78, 'BACKLOG GENERADO', 'Trabajos pendientes reportados en las OT del periodo (los 12 más recientes)');
  cabecera(80, ['N° BIEN', 'EQUIPO', 'FECHA', 'DÍAS', 'PRIORIDAD', 'TRABAJO PENDIENTE']);
  cuerpo(81, 92);
  f('B81', '=LET(m,Filtro*(tblOT[GENERA BACKLOG]="SI"),IF(SUM(m)=0,"Sin backlog generado en el periodo",TAKE(SORTBY(FILTER(HSTACK(tblOT[N° BIEN]&"",tblOT[EQUIPO]&"",fIni,TODAY()-fIni,tblOT[PRIORIDAD]&"",tblOT[DESCRIPCION BACKLOG]&""),m),FILTER(fIni,m),-1),12)))');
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
  f('B97', '=LET(m,fDim*(fIni>0),IF(SUM(m)=0,"Todavía no hay OT",TAKE(SORTBY(FILTER(HSTACK(tblOT[N° BIEN]&"",tblOT[EQUIPO]&"",fIni,tblOT[TIPO MANTTO]&"",' + NUM('DURACION (H)') + ',tblOT[ESTADO EQUIPO]&"",tblOT[TRABAJO REALIZADO]&""),m),FILTER(fIni+IFERROR(--tblOT[HORA INICIO],0),m),-1),10)))');
  R('B97:B106').getFormat().getFont().setBold(true);
  R('D97:D106').setNumberFormat('dd/mm/yy'); R('F97:F106').setNumberFormat('0.0');
  R('D96:G106').getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  regla('E97:E106', '=OR(ISNUMBER(SEARCH("CORRECT",$E97)),ISNUMBER(SEARCH("DAÑO",$E97)))', '', C_CORR);
  regla('G97:G106', '=$G97="INOPERATIVO"', '#FDECEA', ROJO);
  regla('G97:G106', '=$G97="OPERATIVO"', '', VERDE);

  txt('B108', 'DM = 1 − horas de parada en operación ÷ (flota × h/día × días). MTBF = horas disponibles ÷ fallas. MTTR = horas de parada por falla ÷ fallas. Flota, h/día y meta se editan en las celdas amarillas.', 8, false, GRIS);
  R('R:BI').setColumnHidden(true);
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
    const r = t.getRangeBetweenHeaderAndTotal().getValues().filter(f => String(f[0]) !== '' && String(f[0]).indexOf('H-') !== 0).map(f => keep.map(i => f[i]));
    return { h: keep.map(i => h[i]), r: r };
  };
  return JSON.stringify({ ok: true, ot: leer('tblOT', ['PDF', 'DESCRIPCION', 'OBSERVACIONES', 'MATERIALES', 'ARCHIVO']), ind: leer('tblIndirectos', []), tur: leer('tblTurnos', []), rep: leer('tblRepuestos', []) });
}

// ======================= PLANTILLA OT (igual a la PLANTILLA TANY, jala de tblOT) =======================
function crearPlantilla(workbook: ExcelScript.Workbook, rehacer: boolean) {
  const t = workbook.getTable('tblOT');
  if (!t) return;
  let ws = workbook.getWorksheet('PLANTILLA OT');
  if (ws && rehacer) { ws.delete(); ws = undefined; }
  if (ws) return;
  ws = workbook.addWorksheet('PLANTILLA OT');
  ws.setShowGridlines(false);
  const W = ws;
  const R = (a: string) => W.getRange(a);
  const GRIS = '#BFBFBF', NEGRO = '#000000', LINEA = '#D9D9D9';
  // columnas y filas como el original
  const anchos = [120.3, 54.7, 38.9, 49.4, 44.2, 49.4, 50, 29, 17.9, 22.1, 86.2, 32.6, 9, 120];
  'ABCDEFGHIJKLMN'.split('').forEach((c, i) => R(c + ':' + c).getFormat().setColumnWidth(anchos[i]));
  const altos: { [k: number]: number } = { 1: 63.75, 2: 24.75, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 13.5, 9: 15, 10: 15, 11: 15, 12: 12, 13: 12, 14: 12, 15: 16.5, 16: 162, 17: 14.5, 18: 54, 19: 14.5, 20: 115, 21: 16.4, 22: 78, 23: 15, 24: 16.4, 25: 75 };
  Object.keys(altos).forEach(k => R(k + ':' + k).getFormat().setRowHeight(altos[Number(k)]));
  R('A1:L25').getFormat().getFont().setName('Arial');
  R('A1:L25').getFormat().getFont().setSize(10);
  R('A1:L25').getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
  ['A1:L1', 'A2:B2', 'C2:I2', 'J2:L2', 'A3:B3', 'C3:L3', 'A4:B4', 'C4:L4', 'A5:B5', 'C5:L5', 'A6:B6', 'C6:L6', 'A7:B7', 'C7:E7', 'F7:J7', 'A8:L8',
    'A9:B9', 'C9:E9', 'F9:J9', 'K9:L9', 'A10:B10', 'C10:E10', 'F10:J10', 'K10:L10', 'A11:E11', 'F11:L11', 'A12:E14', 'F12:L14', 'A15:L15', 'A16:L16',
    'A17:E17', 'F17:L17', 'A18:E18', 'F18:L18', 'A19:L19', 'A20:L20', 'A21:L21', 'A22:L22', 'A23:B23', 'C23:L23', 'A24:L24', 'A25:L25'].forEach(a => R(a).merge(false));
  // textos fijos
  const fijo = (a: string, v: string, bold: boolean, centro: boolean) => {
    R(a).setValue(v); R(a).getFormat().getFont().setBold(bold);
    R(a).getFormat().setHorizontalAlignment(centro ? ExcelScript.HorizontalAlignment.center : ExcelScript.HorizontalAlignment.left);
  };
  fijo('A1', 'ORDEN DE TRABAJO', true, true); R('A1').getFormat().getFont().setSize(14);
  [['A2', 'TRABAJO REALIZADO'], ['A3', 'ESTADO DE OT'], ['A4', 'EQUIPO'], ['A5', 'N° DE BIEN'], ['A6', 'TIPO DE MANTENIMIENTO'], ['A7', 'FRENTE DE TRABAJO'],
    ['A9', 'FECHA DE INICIO'], ['F9', 'FECHA DE TERMINO'], ['A10', 'HORA INICIAL'], ['F10', 'HORA FINAL'], ['A23', 'ESTADO DE EQUIPO']].forEach(x => fijo(x[0], x[1], true, false));
  [['A8', 'DURACION DE LA TAREA'], ['A11', 'FALLA ENCONTRADA'], ['F11', 'CAUSA DE FALLA'], ['A15', 'DESCRIPCION DE LA TAREA REALIZADA'], ['A17', 'TRABAJADORES'],
    ['F17', 'SUPERVISOR/CAPATAZ'], ['A19', 'MATERIALES USADOS'], ['A21', 'OBSERVACIONES'], ['A24', 'FIRMA DE RESPONSABLES']].forEach(x => { fijo(x[0], x[1], true, true); });
  ['A8:L8', 'A11:L11', 'A15:L15', 'A17:L17', 'A19:L19', 'A21:L21', 'A24:L24'].forEach(a => R(a).getFormat().getFill().setColor(GRIS));
  fijo('F7', 'HOROMETRO', false, true);
  // selector del registro (fuera del área de impresión)
  R('N2').setValue('ID DE LA OT'); R('N2').getFormat().getFont().setBold(true); R('N2').getFormat().getFont().setSize(9);
  R('N3').getFormat().getFill().setColor('#FFF2CC'); R('N3').getFormat().getFont().setBold(true);
  R('N4').setValue('← elige el ID (la lista empieza por la más reciente)'); R('N4').getFormat().getFont().setSize(8); R('N4').getFormat().getFont().setColor('#5F6B73');
  R('P1').setFormula('=SORTBY(tblOT[ID],ROW(tblOT[ID]),-1)');
  R('N3').getDataValidation().setRule({ list: { inCellDropDown: true, source: '=$P$1:$P$5000' } });
  R('P:P').setColumnHidden(true);
  const ids = t.getColumnByName('ID')!.getRangeBetweenHeaderAndTotal().getValues();
  if (ids.length) R('N3').setValue(String(ids[ids.length - 1][0]));
  // fórmulas: cada campo se busca por el ID de N3
  const X = (col: string) => 'IFERROR(INDEX(tblOT[' + col + '],MATCH($N$3,tblOT[ID],0)),"")';
  const T = (col: string) => '=UPPER(' + X(col) + '&"")';
  const LIN = (col: string, sep: string) => '=UPPER(SUBSTITUTE(' + X(col) + '&"","' + sep + '",CHAR(10)))';
  const val = (a: string, f: string, centro: boolean) => {
    R(a).setFormula(f);
    R(a).getFormat().setHorizontalAlignment(centro ? ExcelScript.HorizontalAlignment.center : ExcelScript.HorizontalAlignment.left);
  };
  val('C2', T('TRABAJO REALIZADO'), true); R('C2').getFormat().getFont().setBold(true);
  val('J2', '=LET(n,' + X('N° OT') + '&"",IF(OR(n="",n="SIN ASIGNAR"),"",n))', true); R('J2').getFormat().getFont().setBold(true);
  val('C3', '=LET(e,' + X('ESTADO OT') + '&"",IF(e="","Creada",PROPER(e)))', true);
  val('C4', T('EQUIPO'), true);
  val('C5', T('N° BIEN'), true);
  val('C6', T('TIPO MANTTO'), true);
  val('C7', T('FRENTE'), true);
  val('K7', '=' + X('HOROMETRO/KM'), true);
  val('L7', T('UNIDAD'), true);
  const FECHA = (col: string) => '=LET(v,' + X(col) + ',IF(v="","",IF(ISNUMBER(v),v,IFERROR(DATEVALUE(v),v))))';
  val('C9', FECHA('FECHA INICIO'), true); val('K9', FECHA('FECHA TERMINO'), true);
  R('C9').setNumberFormat('dd/mm/yyyy'); R('K9').setNumberFormat('dd/mm/yyyy');
  const HORA = (col: string) => '=LET(v,' + X(col) + ',IF(v="","",IF(ISNUMBER(v),TEXT(v,"hh:mm"),v&"")))';
  val('C10', HORA('HORA INICIO'), true); val('K10', HORA('HORA FINAL'), true);
  val('A12', LIN('FALLA', ' / '), true); val('F12', LIN('CAUSA', ' / '), true);
  val('A16', LIN('DESCRIPCION', ' / '), false);
  val('A18', LIN('TRABAJADORES', ', '), false);
  val('F18', T('SUPERVISOR'), true);
  val('A20', LIN('MATERIALES', ' / '), false);
  val('A22', LIN('OBSERVACIONES', ' / '), false);
  val('C23', T('ESTADO EQUIPO'), true);
  ['A12', 'F12', 'A16', 'A18', 'F18', 'A20', 'A22'].forEach(a => R(a).getFormat().setWrapText(true));
  // líneas como el formato aprobado
  const linea = (a: string, idx: ExcelScript.BorderIndex, color: string) => {
    const b = R(a).getFormat().getRangeBorder(idx); b.setStyle(ExcelScript.BorderLineStyle.continuous); b.setColor(color); b.setWeight(ExcelScript.BorderWeight.thin);
  };
  [1, 2, 3, 4, 5, 6, 7, 9, 10, 14, 16, 18, 20, 22, 23].forEach(r => linea('A' + r + ':L' + r, ExcelScript.BorderIndex.edgeBottom, r === 1 || r === 7 || r === 10 ? NEGRO : LINEA));
  linea('A1:L25', ExcelScript.BorderIndex.edgeLeft, NEGRO); linea('A1:L25', ExcelScript.BorderIndex.edgeRight, NEGRO);
  linea('A1:L25', ExcelScript.BorderIndex.edgeTop, NEGRO); linea('A1:L25', ExcelScript.BorderIndex.edgeBottom, NEGRO);
  // logos
  const l1 = W.addImage(LOGO_BECHTEL); l1.setLeft(4.5); l1.setTop(5.9); l1.setWidth(70.5); l1.setHeight(53.3);
  const l2 = W.addImage(LOGO_PEMS); l2.setLeft(439.7); l2.setTop(4.4); l2.setWidth(114); l2.setHeight(57);
  // impresión: una hoja vertical
  const pl = W.getPageLayout();
  pl.setPrintArea('A1:L25');
  pl.setOrientation(ExcelScript.PageOrientation.portrait);
  pl.setZoom({ horizontalFitToPages: 1, verticalFitToPages: 1 });
  pl.setCenterHorizontally(true);
  W.getRange('N3').select();
}
const LOGO_BECHTEL = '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';
const LOGO_PEMS = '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';
