// Script de Office: LeerOT  (Bechtel Yanacocha WTP)
// Lo llama el flujo "APP OT DATOS" para el tablero gerencial.
// Solo LEE la tabla tblOT y devuelve sus filas en texto JSON. No modifica nada.

function main(workbook: ExcelScript.Workbook): string {
  const t = workbook.getTable('tblOT');
  if (!t || t.getRowCount() === 0) return JSON.stringify({ ok: true, rows: [] });
  const enc = t.getHeaderRowRange().getValues()[0].map(h => String(h));
  const filas = t.getRangeBetweenHeaderAndTotal().getValues();
  const rows: { [k: string]: string | number | boolean }[] = [];
  for (const f of filas) {
    if (String(f[0]) === '') continue;
    const o: { [k: string]: string | number | boolean } = {};
    enc.forEach((h, i) => {
      // el tablero no necesita textos largos ni rutas
      if (h === 'PDF' || h === 'DESCRIPCION' || h === 'OBSERVACIONES' || h === 'MATERIALES') return;
      o[h] = f[i] as string | number | boolean;
    });
    rows.push(o);
  }
  return JSON.stringify({ ok: true, rows: rows });
}
