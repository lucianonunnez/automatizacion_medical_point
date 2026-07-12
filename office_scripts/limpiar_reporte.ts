// Script 1 (corregido): limpia el Reporte Turnos SMG dentro de Excel.
// Cambios vs la version original:
//  - Hoja por indice (no getActiveWorksheet): con Power Automate "la hoja
//    activa" es impredecible.
//  - No revienta si la tabla ya existe (guard para poder re-ejecutar).
//  - Paciente: ademas de "-" limpia "," y ", " (asi vienen hoy los vacios).
//  - fecha_turno: convierte el TEXTO "2026-07-12" a fecha REAL de Excel
//    (setNumberFormatLocal solo cambia formato, no convierte texto).
//  - hora_turno: convierte el texto "08:30:00.000000" a hora REAL.
//  - Usa la fila real de fin del rango usado (por si no arranca en fila 1).

function main(workbook: ExcelScript.Workbook) {
  let sheet = workbook.getWorksheets()[0];

  let usedRange = sheet.getUsedRange();
  if (!usedRange) return;
  let rowCount = usedRange.getRowCount();
  if (rowCount <= 1) return;

  // ultima fila real (por si el rango usado no arranca en la fila 1)
  let lastRow = usedRange.getRowIndex() + rowCount; // 1-based de la ultima fila

  // A: convertir en tabla SOLO si todavia no hay una
  if (sheet.getTables().length === 0) {
    workbook.addTable(usedRange, true);
  }

  // B: vaciar I y J (brand, brand_paciente)
  sheet.getRange(`I2:J${lastRow}`).clear(ExcelScript.ClearApplyTo.contents);

  // 1: N (estado_turno) -> "Disponible"
  sheet.getRange(`N2:N${lastRow}`).setValue("Disponible");

  // 2: O (tipo_consulta) -> "Programada"
  sheet.getRange(`O2:O${lastRow}`).setValue("Programada");

  // 3: E (paciente) -> vaciar placeholders: "-", "," y ", "
  let rangeE = sheet.getRange(`E2:E${lastRow}`);
  let valuesE = rangeE.getValues();
  for (let i = 0; i < valuesE.length; i++) {
    let v = String(valuesE[i][0] ?? "").trim();
    if (v === "-" || v === "," || v === "") {
      valuesE[i][0] = "";
    }
  }
  rangeE.setValues(valuesE);

  // 4: P (fecha_turno) texto "2026-07-12" -> fecha REAL + formato corto
  let rangeP = sheet.getRange(`P2:P${lastRow}`);
  let valuesP = rangeP.getValues();
  for (let i = 0; i < valuesP.length; i++) {
    let v = valuesP[i][0];
    if (typeof v === "string" && v.trim() !== "") {
      let m = v.trim().match(/^(\d{4})-(\d{2})-(\d{2})/);      // 2026-07-12
      let m2 = v.trim().match(/^(\d{2})\/(\d{2})\/(\d{4})/);   // 12/07/2026
      let serial = 0;
      if (m) {
        serial = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86400000 + 25569;
      } else if (m2) {
        serial = Date.UTC(Number(m2[3]), Number(m2[2]) - 1, Number(m2[1])) / 86400000 + 25569;
      }
      if (serial > 0) valuesP[i][0] = serial;
    }
  }
  rangeP.setValues(valuesP);
  rangeP.setNumberFormatLocal("dd/mm/yyyy");

  // 5: Q (hora_turno) texto "08:30:00.000000" -> hora REAL (fraccion de dia)
  let rangeQ = sheet.getRange(`Q2:Q${lastRow}`);
  let valuesQ = rangeQ.getValues();
  for (let i = 0; i < valuesQ.length; i++) {
    let v = valuesQ[i][0];
    if (typeof v === "string" && v.trim() !== "") {
      let m = v.trim().split(".")[0].match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
      if (m) {
        valuesQ[i][0] = (Number(m[1]) * 3600 + Number(m[2]) * 60 + Number(m[3] ?? 0)) / 86400;
      }
    }
  }
  rangeQ.setValues(valuesQ);
  rangeQ.setNumberFormatLocal("h:mm:ss");

  // 6: R (modalidad_paciente) vacia -> "Virtual/Presencial"
  let rangeR = sheet.getRange(`R2:R${lastRow}`);
  let valuesR = rangeR.getValues();
  for (let i = 0; i < valuesR.length; i++) {
    if (valuesR[i][0] === "" || valuesR[i][0] === null || valuesR[i][0] === undefined) {
      valuesR[i][0] = "Virtual/Presencial";
    }
  }
  rangeR.setValues(valuesR);
}
