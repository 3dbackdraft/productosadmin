const SETTINGS = {
  SPREADSHEET_ID: '15VR06OYW5I0cEFyFP1fVxZF6WuQ-SB5d6W4AKyYJM5o',
  SHEET_NAME: 'PRODUCTOS',
  CATALOG_FOLDER_ID: '1FImExDE_nqe3pomqnLNSrzmQ0sAqaETG',
  CODE_PREFIX: '3DB-'
};

// Estas son las únicas columnas utilizadas por el sistema.
const HEADERS = [
  'Código',
  'Categoría',
  'Producto',
  'Unidad/Pack',
  'Descripción',
  'Material',
  'Tamaño',
  'STL',
  'FOTOS',
  'Precio de costo',
  'Beneficio',
  'Precio sugerido',
  'PRECIO VENTA',
  'Fecha actualización'
];

function doGet(e) {
  try {
    const action = String((e.parameter && e.parameter.action) || 'list');
    if (action === 'nextCode') {
      return json_({ok: true, code: getNextCode_()});
    }
    if (action === 'health') {
      return json_({ok: true, message: '3D Backdraft API activa'});
    }
    return json_({ok: true, products: listProducts_()});
  } catch (error) {
    return json_({ok: false, error: error.message});
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const payload = JSON.parse(
      (e.postData && e.postData.contents) || '{}'
    );
    if (payload.action !== 'addProduct') {
      throw new Error('Acción no válida.');
    }
    return json_(addProduct_(
      payload.product || {},
      payload.images || []
    ));
  } catch (error) {
    return json_({ok: false, error: error.message});
  } finally {
    lock.releaseLock();
  }
}

/**
 * Ejecutar una vez después de pegar el código.
 */
function setup() {
  const sheet = getSheet_();
  ensureHeaders_(sheet);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setBackground('#60bc48')
    .setFontWeight('bold')
    .setFontColor('#241036');
  sheet.getRange('J:M').setNumberFormat('$ #,##0.00');
  sheet.getRange('N:N').setNumberFormat('dd/MM/yyyy HH:mm');
  sheet.autoResizeColumns(1, HEADERS.length);
  completarFechasFaltantes();
}

/**
 * Crea las carpetas de todas las filas que todavía no tienen enlace en FOTOS.
 * Si la carpeta ya existe, la reutiliza.
 */
function crearCarpetasParaProductosExistentes() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = getSheet_();
    ensureHeaders_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const parent = DriveApp.getFolderById(
      SETTINGS.CATALOG_FOLDER_ID
    );
    const rows = sheet
      .getRange(2, 1, lastRow - 1, HEADERS.length)
      .getDisplayValues();

    let created = 0;
    let reused = 0;
    let skipped = 0;

    rows.forEach((row, index) => {
      const code = String(row[0] || '').trim();
      const productName = String(row[2] || '').trim();
      const currentFolderUrl = String(row[8] || '').trim();

      if (!code || !productName || currentFolderUrl) {
        skipped++;
        return;
      }

      const folderName = sanitize_(`${code} - ${productName}`);
      const matching = parent.getFoldersByName(folderName);
      const existed = matching.hasNext();
      const folder = existed
        ? matching.next()
        : parent.createFolder(folderName);

      makeFolderPublic_(folder);
      const linkedText = SpreadsheetApp.newRichTextValue()
        .setText('Abrir fotos')
        .setLinkUrl(folder.getUrl())
        .build();

      sheet.getRange(index + 2, 9).setRichTextValue(linkedText);
      sheet.getRange(index + 2, 14).setValue(new Date());

      if (existed) reused++;
      else created++;
    });

    sheet.getParent().toast(
      `Carpetas procesadas. Nuevas: ${created} · Reutilizadas: ${reused} · Omitidas: ${skipped}`,
      '3D Backdraft',
      10
    );
  } finally {
    lock.releaseLock();
  }
}

/**
 * Completa con la fecha actual las filas que ya tienen producto pero no fecha.
 */
function completarFechasFaltantes() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const productNames = sheet
    .getRange(2, 3, lastRow - 1, 1)
    .getDisplayValues();
  const dates = sheet
    .getRange(2, 14, lastRow - 1, 1)
    .getValues();
  const now = new Date();
  let changed = false;

  productNames.forEach((row, index) => {
    if (String(row[0]).trim() && !dates[index][0]) {
      dates[index][0] = now;
      changed = true;
    }
  });

  if (changed) {
    sheet.getRange(2, 14, dates.length, 1)
      .setValues(dates)
      .setNumberFormat('dd/MM/yyyy HH:mm');
  }
}

/**
 * Se ejecuta automáticamente cuando alguien edita PRODUCTOS.
 */
function registrarFechaAlEditar(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (
    sheet.getName() !== SETTINGS.SHEET_NAME ||
    e.range.getRow() < 2 ||
    e.range.getColumn() === 14
  ) {
    return;
  }
  sheet.getRange(e.range.getRow(), 14)
    .setValue(new Date())
    .setNumberFormat('dd/MM/yyyy HH:mm');
}

/**
 * Revisa las imágenes, las hace visibles para el catálogo y respeta como
 * principal a "01-PRINCIPAL" o a la primera por orden alfabético.
 */
function prepararFotosDelCatalogo() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const folderUrls = sheet
    .getRange(2, 9, lastRow - 1, 1)
    .getDisplayValues()
    .flat();

  folderUrls.forEach(url => {
    const folderId = extractDriveId_(url);
    if (!folderId) return;
    try {
      const folder = DriveApp.getFolderById(folderId);
      makeFolderPublic_(folder);
      const files = getImageFiles_(folder);
      files.forEach(file => makeFilePublic_(file));
    } catch (_) {
      // Se omiten enlaces eliminados o sin permisos.
    }
  });
}

/**
 * Instala una sola vez el control de carpetas, fotos y fechas.
 */
function instalarSincronizacionAutomatica() {
  const handlers = [
    'crearCarpetasParaProductosExistentes',
    'prepararFotosDelCatalogo',
    'registrarFechaAlEditar'
  ];

  ScriptApp.getProjectTriggers()
    .filter(trigger =>
      handlers.indexOf(trigger.getHandlerFunction()) !== -1
    )
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));

  ScriptApp.newTrigger('crearCarpetasParaProductosExistentes')
    .timeBased()
    .everyHours(1)
    .create();

  ScriptApp.newTrigger('prepararFotosDelCatalogo')
    .timeBased()
    .everyHours(1)
    .create();

  ScriptApp.newTrigger('registrarFechaAlEditar')
    .forSpreadsheet(SETTINGS.SPREADSHEET_ID)
    .onEdit()
    .create();

  SpreadsheetApp.openById(SETTINGS.SPREADSHEET_ID).toast(
    'Control automático de carpetas, fotos y fechas instalado.',
    '3D Backdraft',
    8
  );
}

function addProduct_(product, images) {
  if (!product.categoria || !product.producto || !product.descripcion) {
    throw new Error(
      'Completá categoría, producto y descripción.'
    );
  }

  const sheet = getSheet_();
  ensureHeaders_(sheet);
  const code = getNextCode_(sheet);
  const parent = DriveApp.getFolderById(
    SETTINGS.CATALOG_FOLDER_ID
  );
  const folderName = sanitize_(`${code} - ${product.producto}`);
  const matching = parent.getFoldersByName(folderName);
  const folder = matching.hasNext()
    ? matching.next()
    : parent.createFolder(folderName);

  makeFolderPublic_(folder);

  images.forEach((image, index) => {
    if (!image.data || !image.mimeType) return;
    const suffix = index === 0
      ? '01-PRINCIPAL'
      : String(index + 1).padStart(2, '0');
    const extension = extensionFor_(image.mimeType);
    const blob = Utilities.newBlob(
      Utilities.base64Decode(image.data),
      image.mimeType,
      `${code}-${suffix}.${extension}`
    );
    const file = folder.createFile(blob);
    makeFilePublic_(file);
  });

  const row = [
    code,
    product.categoria,
    product.producto,
    Number(product.cantidadPack) || 1,
    product.descripcion,
    product.material || 'PLA',
    product.tamano || '',
    product.stl || '',
    folder.getUrl(),
    parseMoney_(product.precioCosto),
    parseDecimal_(product.beneficio, 1.2),
    parseMoney_(product.precioSugerido),
    parseMoney_(product.precioVenta),
    new Date()
  ];

  sheet.appendRow(row);
  const lastRow = sheet.getLastRow();
  sheet.getRange(lastRow, 10, 1, 4)
    .setNumberFormat('$ #,##0.00');
  sheet.getRange(lastRow, 14)
    .setNumberFormat('dd/MM/yyyy HH:mm');

  return {
    ok: true,
    code,
    nextCode: getNextCode_(sheet),
    folderUrl: folder.getUrl()
  };
}

function listProducts_() {
  const sheet = getSheet_();
  ensureHeaders_(sheet);
  if (sheet.getLastRow() < 2) return [];

  // getValues conserva 6000 como número. getDisplayValues podía convertir
  // "$6,000.00" en 6 según la configuración regional.
  const values = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length)
    .getValues();

  return values
    .filter(row => row[0] && row[2])
    .map(row => ({
      codigo: String(row[0]),
      categoria: String(row[1] || ''),
      producto: String(row[2] || ''),
      cantidadPack: Number(row[3]) || 1,
      descripcion: String(row[4] || ''),
      material: String(row[5] || ''),
      tamano: String(row[6] || ''),
      stl: String(row[7] || ''),
      fotos: String(row[8] || ''),
      fotoPrincipal: getPrincipalImageUrl_(row[8]),
      precioCosto: parseMoney_(row[9]),
      beneficio: parseDecimal_(row[10], 1.2),
      precioSugerido: parseMoney_(row[11]),
      precioVenta: parseMoney_(row[12]),
      fechaActualizacion: row[13] instanceof Date
        ? row[13].toISOString()
        : String(row[13] || '')
    }));
}

function getSheet_() {
  const spreadsheet = SpreadsheetApp.openById(
    SETTINGS.SPREADSHEET_ID
  );
  return spreadsheet.getSheetByName(SETTINGS.SHEET_NAME) ||
    spreadsheet.insertSheet(SETTINGS.SHEET_NAME);
}

function ensureHeaders_(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
}

function getNextCode_(providedSheet) {
  const sheet = providedSheet || getSheet_();
  if (sheet.getLastRow() < 2) {
    return `${SETTINGS.CODE_PREFIX}001`;
  }
  const codes = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, 1)
    .getDisplayValues()
    .flat();
  const max = codes.reduce((value, code) => {
    const match = String(code).match(/(\d+)$/);
    return Math.max(value, match ? Number(match[1]) : 0);
  }, 0);
  return `${SETTINGS.CODE_PREFIX}${String(max + 1).padStart(3, '0')}`;
}

function getPrincipalImageUrl_(folderUrl) {
  const folderId = extractDriveId_(folderUrl);
  if (!folderId) return '';
  try {
    const folder = DriveApp.getFolderById(folderId);
    const files = getImageFiles_(folder);
    if (!files.length) return '';
    return driveImageUrl_(files[0].getId());
  } catch (_) {
    return '';
  }
}

function getImageFiles_(folder) {
  const files = [];
  const iterator = folder.getFiles();
  while (iterator.hasNext()) {
    const file = iterator.next();
    if (String(file.getMimeType()).indexOf('image/') === 0) {
      files.push(file);
    }
  }
  files.sort((a, b) => {
    const aName = a.getName().toUpperCase();
    const bName = b.getName().toUpperCase();
    const aMain = aName.indexOf('01-PRINCIPAL') !== -1 ? 0 : 1;
    const bMain = bName.indexOf('01-PRINCIPAL') !== -1 ? 0 : 1;
    return aMain - bMain || aName.localeCompare(bName);
  });
  return files;
}

function makeFolderPublic_(folder) {
  try {
    folder.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW
    );
  } catch (_) {
    // Algunas cuentas administradas no permiten enlaces públicos.
  }
}

function makeFilePublic_(file) {
  try {
    file.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW
    );
  } catch (_) {
    // Algunas cuentas administradas no permiten enlaces públicos.
  }
}

function driveImageUrl_(fileId) {
  return fileId
    ? `https://drive.google.com/thumbnail?id=${fileId}&sz=w1200`
    : '';
}

function extractDriveId_(url) {
  const match = String(url || '').match(/[-\w]{25,}/);
  return match ? match[0] : '';
}

function parseMoney_(value) {
  if (typeof value === 'number') return value;

  let clean = String(value || '')
    .replace(/[^\d,.-]/g, '')
    .trim();
  if (!clean) return 0;

  const lastComma = clean.lastIndexOf(',');
  const lastDot = clean.lastIndexOf('.');

  if (lastComma !== -1 && lastDot !== -1) {
    clean = lastComma > lastDot
      ? clean.replace(/\./g, '').replace(',', '.')
      : clean.replace(/,/g, '');
  } else if (lastComma !== -1) {
    const decimals = clean.length - lastComma - 1;
    clean = decimals === 3
      ? clean.replace(/,/g, '')
      : clean.replace(',', '.');
  } else if (lastDot !== -1) {
    const decimals = clean.length - lastDot - 1;
    if (decimals === 3) clean = clean.replace(/\./g, '');
  }

  return Number(clean) || 0;
}

function parseDecimal_(value, fallback) {
  if (typeof value === 'number') return value;
  const parsed = Number(String(value || '').replace(',', '.'));
  return Number.isFinite(parsed) ? parsed : fallback;
}

function extensionFor_(mime) {
  return ({
    'image/jpeg': 'jpg',
    'image/png': 'png',
    'image/webp': 'webp',
    'image/gif': 'gif'
  })[mime] || 'jpg';
}

function sanitize_(value) {
  return String(value)
    .replace(/[\\/:*?"<>|#%{}]/g, '-')
    .replace(/\s+/g, ' ')
    .trim();
}

function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
