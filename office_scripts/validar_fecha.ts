// Script 2 (corregido): valida que la primera fecha_turno (P2) sea HOY.
// Cambios vs la version original:
//  - Hoja por indice (no getActiveWorksheet).
//  - Tolera ambos formatos: fecha real de Excel, texto "2026-07-12" (asi
//    viene del sheet) y texto "12/07/2026". La version anterior comparaba
//    getText() contra dd/mm/yyyy y daba SIEMPRE false si P2 venia en ISO.

function main(workbook: ExcelScript.Workbook): boolean {
  let sheet = workbook.getWorksheets()[0];
  let cellP2 = sheet.getRange("P2");

  let today = new Date();
  let y = today.getFullYear();
  let m = today.getMonth() + 1;
  let d = today.getDate();

  // Caso 1: fecha real de Excel (numero serial)
  let raw = cellP2.getValue();
  if (typeof raw === "number" && raw > 0) {
    let fecha = new Date(Math.round((raw - 25569) * 86400000));
    return fecha.getUTCFullYear() === y && fecha.getUTCMonth() + 1 === m && fecha.getUTCDate() === d;
  }

  // Caso 2: texto — probar ISO "2026-07-12" y local "12/07/2026"
  let text = cellP2.getText().trim();
  let iso = text.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) {
    return Number(iso[1]) === y && Number(iso[2]) === m && Number(iso[3]) === d;
  }
  let loc = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (loc) {
    return Number(loc[3]) === y && Number(loc[2]) === m && Number(loc[1]) === d;
  }

  return false;
}
