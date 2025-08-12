/*********** AUXILIARY FUNCTIONS ***********/
function buildObjectFromRow(row, sheet) {
  const values = sheet.getRange(row, 2, 1, 6).getValues()[0];
  return {
    name: String(values[0] ?? ""),
    size: String(values[1] ?? ""),
    description: String(values[2] ?? ""),
    price: parseFloat(values[3]) || 0,
    stock: parseInt(values[4]) || 0,
    status: String(values[5] ?? "")
  };
}

function buildObjectFromForm(data) {
  return {
    name: String(data.name ?? ""),
    size: String(data.size ?? ""),
    description: String(data.description ?? ""),
    price: parseFloat(data.price) || 0,
    stock: parseInt(data.stock) || 0,
    status: "Disponible"
  };
}

function getBaseUrl() {
  return SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Config")
    .getRange("A1")
    .getValue()
    .toString()
    .trim();
}


/*********** MAIN FUNCTIONS ***********/
function loadApiData() {
  showLoader();
  try {
    const baseUrl = getBaseUrl();
    const url = baseUrl + '/api/ClothingItem';
    const options = {
      method: 'get',
      headers: { 'ngrok-skip-browser-warning': 'true' },
      muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(url, options);
    const contentType = response.getHeaders()['Content-Type'] || "";

    if (!contentType.includes("application/json")) {
      closeLoader();
      SpreadsheetApp.getUi().alert("❌ La respuesta no es JSON.");
      Logger.log(response.getContentText());
      return;
    }

    const data = JSON.parse(response.getContentText());
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Ropa");

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, lastCol)
        .clearContent()
        .clearDataValidations()
        .setBorder(false, false, false, false, false, false);
    }

    sheet.getRange("A1:J1").setValues([[  
      "ID", "NOMBRE", "TALLA", "DESCRIPCION", "PRECIO", "STOCK", "ESTADO", "ACCIÓN", "VENTA", "CANTIDAD"
    ]]);

    const rows = data.map(item => [
      item.id,
      item.name,
      item.size,
      item.description,
      item.price,
      item.stock,
      item.status
    ]);

    if (rows.length) {
      sheet.getRange(2, 1, rows.length, 7).setValues(rows);

      const actionRange = sheet.getRange(2, 8, rows.length, 1);
      const validationRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(["Actualizar", "Eliminar"], true)
        .setAllowInvalid(false)
        .build();
      actionRange.setDataValidation(validationRule);

      sheet.getRange(2, 9, rows.length, 1).insertCheckboxes();
      sheet.getRange(2, 10, rows.length, 1).setValue(1);

      sheet.getRange(1, 1, rows.length + 1, 10)
        .setBorder(true, true, true, true, true, true);

      const stockRange = sheet.getRange(2, 6, rows.length, 1);
      const stockValues = stockRange.getValues();

      const saleRange = sheet.getRange(2, 9, rows.length, 1);
      const statusRange = sheet.getRange(2, 7, rows.length, 1);
      
      for (let i = 0; i < rows.length; i++) {
        const status = rows[i][6]; // columna ESTADO
        // Stock 0: fondo rojo, sin checkbox venta
        if (stockValues[i][0] === 0) {
          stockRange.getCell(i + 1, 1).setBackground("#ffcccc").setFontColor("#000000");
          saleRange.getCell(i + 1, 1).clearContent().removeCheckboxes();
        } else {
          stockRange.getCell(i + 1, 1).setBackground(null).setFontColor(null);
        }

        // Si status no es "Disponible", gris toda la fila y sin venta
        if (status.toLowerCase() !== "disponible") {
          sheet.getRange(i + 2, 1, 1, 10).setBackground("#e0e0e0");
          saleRange.getCell(i + 1, 1).clearContent().removeCheckboxes();
        } else {
          // Restaurar fondo normal si es disponible (en caso de recarga)
          sheet.getRange(i + 2, 1, 1, 10).setBackground(null);
          // Si hay stock, checkbox debe estar disponible (se puede ajustar)
          if (stockValues[i][0] > 0) {
            saleRange.getCell(i + 1, 1).insertCheckboxes();
          }
        }
      }
    }

    closeLoader();
  } catch (e) {
    closeLoader();
    SpreadsheetApp.getUi().alert("❌ Error: " + e.message);
  }
}


function showLoader() {
  const html = HtmlService.createHtmlOutputFromFile('loader')
    .setWidth(200)
    .setHeight(150);
  SpreadsheetApp.getUi().showModalDialog(html, 'Cargando...');
}

function closeLoader() {
  SpreadsheetApp.getActiveSpreadsheet().toast("✅ Datos cargados correctamente.");
}

function executeAction(e) {
  if (!e) return;

  const sheet = e.source.getActiveSheet();
  const col = e.range.getColumn();
  const row = e.range.getRow();

  if (col !== 8 || row === 1) return;

  const action = e.value;
  const id = sheet.getRange(row, 1).getValue();

  if (action === "Eliminar") {
    deleteData(id);
  } else if (action === "Actualizar") {
    updateData(id, row, sheet);
  }

  sheet.getRange(row, 8).setValue("");
}

function updateData(id, row, sheet) {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('¿Actualizar registro?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  const url = `${getBaseUrl()}/api/ClothingItem/${id}`;
  const update = buildObjectFromRow(row, sheet);

  const options = {
    method: 'put',
    headers: { 'ngrok-skip-browser-warning': 'true' },
    contentType: "application/json",
    payload: JSON.stringify(update),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    if (response.getResponseCode() >= 200 && response.getResponseCode() < 300) {
      SpreadsheetApp.getActiveSpreadsheet().toast("✅ Registro actualizado con éxito");
      loadApiData();
    } else {
      SpreadsheetApp.getActiveSpreadsheet().toast("❌ Error: " + response.getContentText());
    }
  } catch (error) {
    SpreadsheetApp.getActiveSpreadsheet().toast("❌ Error al actualizar: " + error.message);
  }
}

function deleteData(id) {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('¿Eliminar registro?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  const url = `${getBaseUrl()}/api/ClothingItem/${id}`;
  const options = {
    method: 'delete',
    headers: { 'ngrok-skip-browser-warning': 'true' },
    muteHttpExceptions: true
  };

  try {
    UrlFetchApp.fetch(url, options);
    SpreadsheetApp.getActiveSpreadsheet().toast("Registro eliminado con éxito.");
    loadApiData();
  } catch (error) {
    SpreadsheetApp.getActiveSpreadsheet().toast("Error al eliminar: " + error.message);
  }
}

function showForm() {
  const html = HtmlService.createHtmlOutputFromFile('form')
    .setWidth(400)
    .setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, 'Formulario');
}

function processForm(data) {
  const postData = buildObjectFromForm(data);
  const url = `${getBaseUrl()}/api/ClothingItem/`;

  const options = {
    method: 'post',
    headers: { 'ngrok-skip-browser-warning': 'true' },
    contentType: "application/json",
    payload: JSON.stringify(postData),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    if (response.getResponseCode() >= 400) {
      throw new Error(response.getContentText());
    }
  } catch (error) {
    throw new Error(error.message);
  }

  loadApiData();
  return "Formulario enviado correctamente";
}

function executeSale() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  const ui = SpreadsheetApp.getUi();

  const items = data.slice(1)
    .filter(row => row[8] === true)
    .map(row => ({
      clothingItemId: row[0],
      name: row[1],
      quantity: row[9]
    }));

  if (!items.length) {
    ui.alert("No se ha seleccionado ningún producto.");
    return;
  }

  const summary = items.map(p => `• ${p.name} (${p.quantity})`).join("\n");
  if (ui.alert("Confirmar venta", summary, ui.ButtonSet.YES_NO) !== ui.Button.YES) {
    sheet.getRange(2, 9, data.length - 1, 1).clearContent();
    return;
  }

  const url = `${getBaseUrl()}/api/sales/`;
  const options = {
    method: 'post',
    headers: { 'ngrok-skip-browser-warning': 'true' },
    contentType: "application/json",
    payload: JSON.stringify({ items }),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    if (response.getResponseCode() >= 400) {
      throw new Error(response.getContentText());
    }
  } catch (error) {
    throw new Error(error.message);
  }

  loadApiData();
  loadSalesData(); 
}
