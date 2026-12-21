// Script de Office: GuardarOT  (Bechtel Yanacocha WTP)
// Lo llama el flujo de Power Automate "APP OT". Recibe los datos de la app (texto JSON)
// y la ruta del PDF guardado en OneDrive.
// La primera vez crea solo las hojas y tablas: OT, REPUESTOS, NO_PRODUCTIVO y TURNOS.
// Si el ID ya existe, actualiza esa fila (no duplica).

function main(workbook: ExcelScript.Workbook, datos: string, rutaPdf: string): string {
  const d = JSON.parse(datos) as { [k: string]: unknown };
  const accion = String(d.accion || 'ot');
  if (['ot', 'indirecto', 'turno'].indexOf(accion) < 0) return 'IGNORADO ' + accion; // lecturas u otras acciones no escriben nada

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
    return 'OK ' + accion;
  }

  // --- OT ---
  const tO = tabla('OT', 'tblOT', OT);
  const fila = OT.map(c => {
    if (c[1] === 'registro') return fechaPeru(String(d.registro || ''));
    if (c[1] === 'pdf') return rutaPdf || '';
    if (c[1] === 'ot') return d.ot ? val(d.ot) : 'SIN ASIGNAR';
    return val(d[c[1]]);
  });
  guardar(tO, fila, OT.length - 1);
  ordenar(tO, OT);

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
  return 'OK ot ' + d.id;
}
