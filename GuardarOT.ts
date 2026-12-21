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
  ['fIni', 'Filtro', 'esCorr'].forEach(n => { const it = workbook.getNamedItem(n); if (it) it.delete(); });
  ws = workbook.addWorksheet('DASHBOARD');
  ws.setPosition(0);
  ws.setShowGridlines(false);
  const AZ = '#13293A', MID = '#1F3B4D', GRIS = '#5F6B73', CLARO = '#EEF2F5', AMA = '#FFF2CC';
  const setF = (a: string, f: string) => ws!.getRange(a).setFormula(f);
  const txt = (a: string, v: string, size: number, bold: boolean, color: string) => {
    const r = ws!.getRange(a); r.setValue(v); r.getFormat().getFont().setSize(size); r.getFormat().getFont().setBold(bold); r.getFormat().getFont().setColor(color); r.getFormat().getFont().setName('Arial');
  };
  const head = (a: string) => { const r = ws!.getRange(a); r.getFormat().getFill().setColor(MID); r.getFormat().getFont().setColor('#FFFFFF'); r.getFormat().getFont().setBold(true); r.getFormat().getFont().setSize(9); r.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center); r.getFormat().setWrapText(true); };
  ws.getRange('A:A').getFormat().setColumnWidth(12);
  ws.getRange('B:B').getFormat().setColumnWidth(150);
  ws.getRange('C:J').getFormat().setColumnWidth(95);
  ws.getRange('K:K').getFormat().setColumnWidth(20);
  ws.getRange('A:Z').getFormat().getFont().setName('Arial');

  txt('B2', 'DASHBOARD DE MANTENIMIENTO · YANACOCHA WTP', 18, true, AZ);
  txt('B3', 'Se actualiza solo con cada OT que llega desde la app. Cambia los filtros (celdas amarillas).', 9, false, GRIS);
  // ---- filtros ----
  [['B5', 'DESDE'], ['C5', 'HASTA'], ['D5', 'FRENTE'], ['E5', 'TURNO'], ['F5', 'TIPO DE EQUIPO']].forEach(x => txt(x[0], x[1], 8, true, GRIS));
  ws.getRange('F6:H6').merge(false); ws.getRange('F5:H5').merge(false);
  setF('B6', '=TODAY()-29'); setF('C6', '=TODAY()');
  ws.getRange('D6').setValue('TODOS'); ws.getRange('E6').setValue('TODOS'); ws.getRange('F6').setValue('TODOS');
  ws.getRange('B6:C6').setNumberFormat('dd/mm/yyyy');
  const fil = ws.getRange('B6:H6'); fil.getFormat().getFill().setColor(AMA); fil.getFormat().getFont().setBold(true); fil.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  txt('I6', '← Desde/Hasta: escribe la fecha (por defecto, últimos 30 días)', 8, false, GRIS);
  // listas para los filtros (columna oculta Z)
  setF('Z1', '="TODOS"');
  setF('Z2', '=SORT(UNIQUE(FILTER(tblOT[EQUIPO],tblOT[EQUIPO]<>"")))');
  ws.getRange('Y1:Y5').setValues([['TODOS'], ['ESTE'], ['OESTE'], ['CAJAMARCA'], ['TALLER']]);
  ws.getRange('X1:X3').setValues([['TODOS'], ['DIA'], ['NOCHE']]);
  ws.getRange('D6').getDataValidation().setRule({ list: { inCellDropDown: true, source: '=$Y$1:$Y$5' } });
  ws.getRange('E6').getDataValidation().setRule({ list: { inCellDropDown: true, source: '=$X$1:$X$3' } });
  ws.getRange('F6').getDataValidation().setRule({ list: { inCellDropDown: true, source: '=$Z$1:$Z$200' } });
  ws.getRange('X:Z').setColumnHidden(true);
  // ---- nombres (filtro común a todo el dashboard) ----
  workbook.addNamedItem('fIni', '=IF(ISNUMBER(tblOT[FECHA INICIO]),tblOT[FECHA INICIO],IFERROR(DATEVALUE(tblOT[FECHA INICIO]),0))');
  workbook.addNamedItem('Filtro', '=(fIni>=DASHBOARD!$B$6)*(fIni<=DASHBOARD!$C$6)*IF(DASHBOARD!$D$6="TODOS",1,tblOT[FRENTE]=DASHBOARD!$D$6)*IF(DASHBOARD!$E$6="TODOS",1,tblOT[TURNO]=DASHBOARD!$E$6)*IF(DASHBOARD!$F$6="TODOS",1,tblOT[EQUIPO]=DASHBOARD!$F$6)');
  workbook.addNamedItem('esCorr', '=ISNUMBER(SEARCH("CORRECTIVO",tblOT[TIPO MANTTO]))+ISNUMBER(SEARCH("DAÑO",tblOT[TIPO MANTTO]))');
  const NUM = (col: string) => 'IFERROR(--tblOT[' + col + '],0)';
  // ---- KPIs ----
  const K: string[][] = [
    ['OT EJECUTADAS', '=SUM(Filtro)', '#,##0', 'En el periodo'],
    ['% PROGRAMADO', '=IFERROR(1-D9/B9,0)', '0%', 'OT que no son correctivas · meta 60%'],
    ['CORRECTIVOS', '=SUM(Filtro*(esCorr>0))', '#,##0', 'Incluye daños operacionales'],
    ['HORAS HOMBRE', '=SUM(Filtro*' + NUM('HORAS HOMBRE') + ')', '#,##0.0', 'Duración × trabajadores'],
    ['HORAS DE PARADA', '=SUM(Filtro*(tblOT[AFECTA OPERACION]="SI")*' + NUM('HORAS PARADA') + ')', '#,##0.0', 'Paradas en horas de operación'],
    ['MTTR (h)', '=IFERROR(SUM(Filtro*(tblOT[CLASIF KPI]="FALLA")*' + NUM('HORAS PARADA') + ')/SUM(Filtro*(tblOT[CLASIF KPI]="FALLA")),0)', '0.0', 'Tiempo medio para reparar una falla'],
    ['BACKLOG GENERADO', '=SUM(Filtro*(tblOT[GENERA BACKLOG]="SI"))', '#,##0', 'Trabajos pendientes'],
    ['CERRARON INOPERATIVOS', '=SUM(Filtro*(tblOT[ESTADO EQUIPO]="INOPERATIVO"))', '#,##0', 'Equipo quedó parado']];
  const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'];
  K.forEach((k, i) => {
    const c = cols[i];
    txt(c + '8', k[0], 8, true, GRIS);
    setF(c + '9', k[1]); ws!.getRange(c + '9').setNumberFormat(k[2]); ws!.getRange(c + '9').getFormat().getFont().setSize(20); ws!.getRange(c + '9').getFormat().getFont().setBold(true); ws!.getRange(c + '9').getFormat().getFont().setColor(AZ);
    txt(c + '10', k[3], 7, false, GRIS);
  });
  const kp = ws.getRange('B8:I10'); kp.getFormat().getFill().setColor(CLARO); kp.getFormat().setWrapText(true); kp.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.left);
  ws.getRange('8:8').getFormat().setRowHeight(24); ws.getRange('9:9').getFormat().setRowHeight(30); ws.getRange('10:10').getFormat().setRowHeight(22);

  // ---- lo que hay que decidir ----
  txt('B12', 'LO QUE HAY QUE DECIDIR', 12, true, AZ);
  const bad = 'LET(b,FILTER(tblOT[N° BIEN],Filtro*(esCorr>0),""),u,UNIQUE(b),c,BYROW(u,LAMBDA(x,SUM(--(b=x)))),IF(ROWS(u)*(INDEX(u,1)<>"")=0,"",INDEX(SORTBY(u,c,-1),1)&" con "&MAX(c)&" correctivos"))';
  const sis = 'LET(s,FILTER(tblOT[SISTEMA],Filtro*(esCorr>0)*(tblOT[SISTEMA]<>""),""),u,UNIQUE(s),c,BYROW(u,LAMBDA(x,SUM(--(s=x)))),IF(INDEX(u,1)="","",INDEX(SORTBY(u,c,-1),1)&" ("&MAX(c)&" correctivos)"))';
  const ins = [
    '=IF(C9="","","● Equipo con más correctivos: "&IFERROR(' + bad + ',"—")&". Revisar con el proveedor si conviene cambiarlo o hacerle mantenimiento mayor.")',
    '=IF(D9=0,"● Sin correctivos en el periodo.","● Sistema que más falla: "&IFERROR(' + sis + ',"—")&". Enfocar inspecciones y stock de repuestos en ese sistema.")',
    '=IF(B9=0,"","● "&TEXT(C9,"0%")&" de las OT fueron programadas. "&IF(C9>=0.6,"Buen nivel: mantener el cumplimiento del programa.","Más correctivo que lo deseable: revisar cumplimiento del programa de PM y engrases."))',
    '=IF(B9=0,"","● MTTR de "&TEXT(G9,"0.0")&" h y "&TEXT(F9,"0.0")&" h de parada en horas de operación. "&IF(I9>0,I9&" OT cerraron con el equipo INOPERATIVO: confirmar repuesto y fecha de atención.",""))',
    '=IF(H9=0,"● Sin backlog nuevo en el periodo.","● "&H9&" backlog nuevos: ver la lista de pendientes abajo y asignarles fecha.")'];
  ins.forEach((f, i) => { const r = 13 + i; ws!.getRange('B' + r + ':J' + r).merge(false); setF('B' + r, f); ws!.getRange('B' + r).getFormat().setWrapText(true); ws!.getRange(r + ':' + r).getFormat().setRowHeight(28); });

  // ---- tablas (fórmulas que se expanden solas) ----
  const bloque = (fila: number, titulo: string, sub: string, cab: string[], formula: string) => {
    txt('B' + fila, titulo, 12, true, AZ); txt('B' + (fila + 1), sub, 8, false, GRIS);
    const h = ws!.getRange('B' + (fila + 2)).getResizedRange(0, cab.length - 1); h.setValues([cab]); head(h.getAddress());
    setF('B' + (fila + 3), formula);
  };
  // 1. OT por semana: programadas vs correctivos
  bloque(19, 'OT POR SEMANA', 'Programadas vs. correctivas en el periodo', ['SEMANA DEL', 'PROGRAMADAS', 'CORRECTIVAS', 'TOTAL'],
    '=LET(d,DASHBOARD!$B$6,n,ROUNDUP((DASHBOARD!$C$6-d+1)/7,0),w,SEQUENCE(MIN(n,16),1,d,7),t,BYROW(w,LAMBDA(x,SUM(Filtro*(fIni>=x)*(fIni<x+7)))),c,BYROW(w,LAMBDA(x,SUM(Filtro*(fIni>=x)*(fIni<x+7)*(esCorr>0)))),HSTACK(w,t-c,c,t))');
  ws.getRange('B22:B37').setNumberFormat('dd/mm');
  // 2. por tipo de mantenimiento
  bloque(40, 'OT POR TIPO DE MANTENIMIENTO', 'Cantidad y horas hombre', ['TIPO', 'OT', 'HH'],
    '=LET(t,FILTER(tblOT[TIPO MANTTO],Filtro,""),h,FILTER(' + NUM('HORAS HOMBRE') + ',Filtro,0),u,UNIQUE(t),c,BYROW(u,LAMBDA(x,SUM(--(t=x)))),hh,BYROW(u,LAMBDA(x,SUM((t=x)*h))),IF(INDEX(u,1)="","Sin datos",SORTBY(HSTACK(u,c,hh),c,-1)))');
  // 3. equipos con más correctivos
  bloque(52, 'EQUIPOS CON MÁS CORRECTIVOS', 'Candidatos a revisión con el proveedor', ['N° BIEN', 'EQUIPO', 'CORRECTIVOS', 'HORAS PARADA', 'HH'],
    '=LET(m,Filtro*(esCorr>0),b,FILTER(tblOT[N° BIEN],m,""),e,FILTER(tblOT[EQUIPO],m,""),p,FILTER(' + NUM('HORAS PARADA') + ',m,0),h,FILTER(' + NUM('HORAS HOMBRE') + ',m,0),u,UNIQUE(b),IF(INDEX(u,1)="","Sin correctivos",TAKE(SORTBY(HSTACK(u,BYROW(u,LAMBDA(x,INDEX(FILTER(e,b=x),1))),BYROW(u,LAMBDA(x,SUM(--(b=x)))),BYROW(u,LAMBDA(x,SUM((b=x)*p))),BYROW(u,LAMBDA(x,SUM((b=x)*h)))),BYROW(u,LAMBDA(x,SUM(--(b=x)))),-1),10)))');
  // 4. sistemas y modos de falla
  bloque(66, 'SISTEMAS QUE FALLAN', 'Correctivos por sistema y modo de falla más repetido', ['SISTEMA', 'CORRECTIVOS', 'MODO DE FALLA MÁS REPETIDO'],
    '=LET(m,Filtro*(esCorr>0)*(tblOT[SISTEMA]<>""),s,FILTER(tblOT[SISTEMA],m,""),md,FILTER(tblOT[MODO FALLA],m,""),u,UNIQUE(s),IF(INDEX(u,1)="","Sin datos",TAKE(SORTBY(HSTACK(u,BYROW(u,LAMBDA(x,SUM(--(s=x)))),BYROW(u,LAMBDA(x,LET(z,FILTER(md,(s=x)*(md<>""),"—"),q,UNIQUE(z),INDEX(SORTBY(q,BYROW(q,LAMBDA(y,SUM(--(z=y)))),-1),1))))),BYROW(u,LAMBDA(x,SUM(--(s=x)))),-1),10)))');
  // 5. frente y turno
  bloque(80, 'CARGA POR FRENTE Y TURNO', 'OT y horas hombre', ['FRENTE', 'TURNO', 'OT', 'HH'],
    '=LET(f,FILTER(tblOT[FRENTE]&"|"&tblOT[TURNO],Filtro,""),h,FILTER(' + NUM('HORAS HOMBRE') + ',Filtro,0),u,UNIQUE(f),IF(INDEX(u,1)="","Sin datos",SORTBY(HSTACK(TEXTBEFORE(u,"|"),TEXTAFTER(u,"|"),BYROW(u,LAMBDA(x,SUM(--(f=x)))),BYROW(u,LAMBDA(x,SUM((f=x)*h)))),TEXTBEFORE(u,"|"),1)))');
  // 6. backlog pendiente
  bloque(92, 'BACKLOG GENERADO (ÚLTIMOS 15)', 'Trabajos pendientes reportados en las OT del periodo', ['FECHA', 'N° BIEN', 'EQUIPO', 'PRIORIDAD', 'DESCRIPCIÓN DEL BACKLOG'],
    '=LET(m,Filtro*(tblOT[GENERA BACKLOG]="SI"),IF(SUM(m)=0,"Sin backlog en el periodo",TAKE(SORTBY(FILTER(HSTACK(fIni,tblOT[N° BIEN],tblOT[EQUIPO],tblOT[PRIORIDAD],tblOT[DESCRIPCION BACKLOG]),m),FILTER(fIni,m),-1),15)))');
  ws.getRange('B95:B109').setNumberFormat('dd/mm/yyyy');

  // ---- gráficos ----
  const graf = (tipo: ExcelScript.ChartType, rango: string, arriba: string, abajo: string, titulo: string) => {
    const ch = ws!.addChart(tipo, ws!.getRange(rango), ExcelScript.ChartSeriesBy.columns);
    ch.setPosition(arriba, abajo); ch.getTitle().setText(titulo); ch.getTitle().getFormat().getFont().setSize(11);
    ch.getLegend().setPosition(ExcelScript.ChartLegendPosition.bottom);
    return ch;
  };
  const c1 = graf(ExcelScript.ChartType.columnStacked, 'C21:D37', 'F19', 'L37', 'OT por semana');
  c1.getSeries().forEach(sr => sr.setXAxisValues(ws!.getRange('B22:B37')));
  c1.getAxes().getCategoryAxis().setCategoryType(ExcelScript.ChartAxisCategoryType.textAxis);
  c1.getSeries()[0].getFormat().getFill().setSolidColor('#257DE0'); c1.getSeries()[1].getFormat().getFill().setSolidColor('#F47230');
  const c2 = graf(ExcelScript.ChartType.barClustered, 'D54:D64', 'H52', 'L65', 'Correctivos por equipo');
  c2.getSeries()[0].setXAxisValues(ws.getRange('B55:B64'));
  c2.getSeries()[0].getFormat().getFill().setSolidColor('#F47230'); c2.getLegend().setVisible(false);
  c2.getAxes().getCategoryAxis().setReversePlotOrder(true);
  const c3 = graf(ExcelScript.ChartType.barClustered, 'B68:C78', 'F66', 'L79', 'Correctivos por sistema');
  c3.getSeries()[0].getFormat().getFill().setSolidColor('#257DE0'); c3.getLegend().setVisible(false);
  c3.getAxes().getCategoryAxis().setReversePlotOrder(true);
  const c4 = graf(ExcelScript.ChartType.pie, 'B42:C49', 'F40', 'L51', 'OT por tipo de mantenimiento');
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
