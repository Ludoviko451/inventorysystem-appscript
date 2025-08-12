function loadSalesData() {
  try {
    const baseUrl = getBaseUrl();
    const url = baseUrl + '/api/sales';
    const options = {
      method: 'get',
      headers: { 'ngrok-skip-browser-warning': 'true' },
      muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(url, options);
    const textResponse = response.getContentText();

    let data;
    try {
      data = JSON.parse(textResponse);
    } catch (err) {
      SpreadsheetApp.getUi().alert("❌ Error al procesar datos de ventas.");
      Logger.log(textResponse);
      return;
    }

    const salesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Ventas");

    const lastRow = salesSheet.getLastRow();
    if (lastRow > 1) {
      const clearRange = salesSheet.getRange(2, 1, lastRow - 1, 7);
      clearRange.clear({ contentsOnly: true, validationsOnly: true });
      clearRange.setBorder(false, false, false, false, false, false);
    }

    salesSheet.getRange("A1:G1").setValues([[
      "ID VENTA", "FECHA", "NOMBRE ITEM", "PRECIO", "CANTIDAD", "TOTAL", "ELIMINAR"
    ]]);

    const rows = data.flatMap(sale =>
      sale.items.map(prod => [
        sale.id,
        sale.date,
        prod.clothingItem.name,
        prod.clothingItem.price,
        prod.quantity,
        sale.total,
        "Sin acción"  // Action column default value
      ])
    );

    if (rows.length === 0) {
      SpreadsheetApp.getUi().alert("No hay ventas registradas.");
      return;
    }

    salesSheet.getRange(2, 1, rows.length, 7).setValues(rows);

    const actionRange = salesSheet.getRange(2, 7, rows.length, 1);
    const validationRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Eliminar", "Sin acción"], true)
      .setAllowInvalid(false)
      .build();
    actionRange.setDataValidation(validationRule);

    salesSheet.getRange(1, 1, rows.length + 1, 7)
      .setBorder(true, true, true, true, true, true);

  } catch (e) {
    Logger.log("Error: " + e);
  }
}

function executeDelete(e) {
  if (!e) return;

  const sheet = e.source.getActiveSheet();
  const col = e.range.getColumn();
  const row = e.range.getRow();

  if (col !== 7 || row === 1) return;

  const action = e.value;
  const id = sheet.getRange(row, 1).getValue();
  const stock = sheet.getRange(row, 5).getValue();

  // Block delete if stock is 0
  if (stock === 0 && action === "Eliminar") {
    SpreadsheetApp.getActiveSpreadsheet().toast("⚠ No se puede eliminar: Stock = 0");
    sheet.getRange(row, 7).setValue("Sin acción");
    return;
  }

  if (action === "Eliminar") {
    deleteSale(id);
    sheet.deleteRow(row);
  }
}

function deleteSale(id) {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert('¿Estás seguro de querer eliminar el registro?', ui.ButtonSet.YES_NO);

  if (response !== ui.Button.YES) {
    SpreadsheetApp.getActiveSpreadsheet().toast("Acción cancelada");
    return;
  }

  const url = `${getBaseUrl()}/api/sales/${id}`;
  const options = {
    method: 'delete',
    headers: { 'ngrok-skip-browser-warning': 'true' },
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    Logger.log("Código de respuesta: " + response.getResponseCode());
    Logger.log("Respuesta del servidor: " + response.getContentText());
    SpreadsheetApp.getActiveSpreadsheet().toast("✅ Registro eliminado con éxito.");
  } catch (error) {
    Logger.log("Error al eliminar el ítem: " + error.message);
    SpreadsheetApp.getActiveSpreadsheet().toast("❌ Error al eliminar el ítem.");
  }

  loadSalesData();
}
