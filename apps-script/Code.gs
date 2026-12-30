const ADMIN_KEY = 'REPLACE_WITH_A_LONG_RANDOM_SECRET';
const PRODUCTS_SHEET = 'Products';
const ORDERS_SHEET = 'Orders';

function setup() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  getSheet_(spreadsheet, PRODUCTS_SHEET, ['id', 'product_json']);
  getSheet_(spreadsheet, ORDERS_SHEET, [
    'ref', 'date', 'product', 'category', 'size', 'color', 'qty', 'total',
    'first', 'last', 'phone', 'wilaya', 'commune', 'address'
  ]);
}

function doGet(e) {
  const callback = e.parameter.callback;
  if (!callback || !/^[A-Za-z_$][\w.$]*$/.test(callback)) {
    return json_({ ok: false, error: 'JSONP callback required' });
  }

  const rows = getSheet_(SpreadsheetApp.getActiveSpreadsheet(), PRODUCTS_SHEET, ['id', 'product_json'])
    .getDataRange().getValues().slice(1);
  const products = rows
    .filter(row => row[0] && row[1])
    .map(row => JSON.parse(row[1]));
  return ContentService.createTextOutput(`${callback}(${JSON.stringify({ ok: true, products })})`)
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doPost(e) {
  try {
    const request = JSON.parse(e.postData.contents);
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (request.action === 'saveProduct') {
      requireAdmin_(request.key);
      const product = saveProductImages_(request.product);
      const sheet = getSheet_(spreadsheet, PRODUCTS_SHEET, ['id', 'product_json']);
      const rows = sheet.getDataRange().getValues();
      const rowIndex = rows.findIndex((row, i) => i > 0 && row[0] === product.id);
      const values = [product.id, JSON.stringify(product)];
      if (rowIndex < 0) sheet.appendRow(values);
      else sheet.getRange(rowIndex + 1, 1, 1, values.length).setValues([values]);
      return json_({ ok: true, product });
    }

    if (request.action === 'deleteProduct') {
      requireAdmin_(request.key);
      const sheet = getSheet_(spreadsheet, PRODUCTS_SHEET, ['id', 'product_json']);
      const rows = sheet.getDataRange().getValues();
      const rowIndex = rows.findIndex((row, i) => i > 0 && row[0] === request.id);
      if (rowIndex >= 0) sheet.deleteRow(rowIndex + 1);
      return json_({ ok: true });
    }

    if (request.action === 'saveOrder') {
      const order = request.order;
      const sheet = getSheet_(spreadsheet, ORDERS_SHEET, [
        'ref', 'date', 'product', 'category', 'size', 'color', 'qty', 'total',
        'first', 'last', 'phone', 'wilaya', 'commune', 'address'
      ]);
      sheet.appendRow([
        order.ref, order.date, order.product, order.category, order.size, order.color || '',
        order.qty, order.total, order.first, order.last, order.phone, order.wilaya,
        order.commune, order.address
      ]);
      return json_({ ok: true });
    }

    throw new Error('Unknown action');
  } catch (error) {
    return json_({ ok: false, error: String(error.message || error) });
  }
}

function saveProductImages_(product) {
  const images = Array.isArray(product.images) && product.images.length
    ? product.images
    : product.image ? [product.image] : [];
  const savedImages = images.map(image => {
    const match = /^data:(image\/[a-zA-Z0-9.+-]+);base64,([\s\S]+)$/.exec(image);
    if (!match) return image;
    const blob = Utilities.newBlob(
      Utilities.base64Decode(match[2]),
      match[1],
      `${product.id}-${Utilities.getUuid()}.jpg`
    );
    const file = DriveApp.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return `https://drive.google.com/uc?export=view&id=${file.getId()}`;
  });
  return { ...product, images: savedImages, image: savedImages[0] || '' };
}

function getSheet_(spreadsheet, name, headers) {
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) sheet = spreadsheet.insertSheet(name);
  if (sheet.getLastRow() === 0) sheet.appendRow(headers);
  return sheet;
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

function requireAdmin_(key) {
  if (ADMIN_KEY === 'REPLACE_WITH_A_LONG_RANDOM_SECRET' || key !== ADMIN_KEY) {
    throw new Error('Invalid admin key');
  }
}
