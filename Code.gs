const SETTINGS = {
  SPREADSHEET_ID: '15VR06OYW5I0cEFyFP1fVxZF6WuQ-SB5d6W4AKyYJM5o',
  SHEET_NAME: 'PRODUCTOS',
  CATALOG_FOLDER_ID: '1FImExDE_nqe3pomqnLNSrzmQ0sAqaETG',
  CODE_PREFIX: '3DB-'
};

const API_VERSION = '2026-07-29-schema-by-header-v2';

// Estas son las únicas columnas utilizadas por el sistema.
const HEADERS = [
  'Código',
  'Categoría',
  'Sub categoría',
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
      return json_({
        ok: true,
        version: API_VERSION,
        code: getNextCode_()
      });
    }
    if (action === 'health') {
      return json_({
        ok: true,
        version: API_VERSION,
        message: '3D Backdraft API activa'
      });
    }
    if (action === 'images') {
      return json_({
        ok: true,
        version: API_VERSION,
        images: getProductImagesByCode_(
          String(e.parameter.code || '')
        )
      });
    }
    return json_({
      ok: true,
      version: API_VERSION,
      products: listProducts_()
    });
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
    if (
      payload.action !== 'addProduct' &&
      payload.action !== 'updateProduct'
    ) {
      throw new Error('Acción no válida.');
    }
    return json_(
      payload.action === 'updateProduct'
        ? updateProduct_(payload.product || {}, payload.images || [])
        : addProduct_(payload.product || {}, payload.images || [])
    );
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
  migrateSchema_(sheet);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setBackground('#60bc48')
    .setFontWeight('bold')
    .setFontColor('#241036');
  sheet.getRange('K:N').setNumberFormat('$ #,##0.00');
  sheet.getRange('O:O').setNumberFormat('dd/MM/yyyy HH:mm');
  sheet.autoResizeColumns(1, HEADERS.length);
  completarFechasFaltantes();
}

/**
 * Crea las carpetas faltantes y renombra las existentes con el formato:
 * Código - Categoría - Producto
 *
 * Renombrar una carpeta no cambia su enlace ni elimina sus fotografías.
 */
function crearCarpetasParaProductosExistentes() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = getSheet_();
    migrateSchema_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const parent = DriveApp.getFolderById(
      SETTINGS.CATALOG_FOLDER_ID
    );
    const rows = sheet
      .getRange(2, 1, lastRow - 1, HEADERS.length)
      .getDisplayValues();
    const folderUrls = getFolderUrls_(sheet, 2, lastRow - 1);

    let created = 0;
    let reused = 0;
    let renamed = 0;
    let skipped = 0;

    rows.forEach((row, index) => {
      const code = String(row[0] || '').trim();
      const category = String(row[1] || '').trim();
      const productName = String(row[3] || '').trim();
      const currentFolderUrl = folderUrls[index];

      if (!code || !category || !productName) {
        skipped++;
        return;
      }

      const folderName = buildFolderName_(
        code,
        category,
        productName
      );
      let folder = null;

      // Primero se intenta recuperar la carpeta ya vinculada en FOTOS.
      const linkedFolderId = extractDriveId_(currentFolderUrl);
      if (linkedFolderId) {
        try {
          folder = DriveApp.getFolderById(linkedFolderId);
          reused++;
        } catch (_) {
          folder = null;
        }
      }

      // Si no hay vínculo válido, se busca una carpeta con el nombre nuevo.
      if (!folder) {
        const matching = parent.getFoldersByName(folderName);
        if (matching.hasNext()) {
          folder = matching.next();
          reused++;
        }
      }

      // También se reconoce el formato anterior para evitar duplicados.
      if (!folder) {
        const legacyName = sanitize_(`${code} - ${productName}`);
        const legacyMatching = parent.getFoldersByName(legacyName);
        if (legacyMatching.hasNext()) {
          folder = legacyMatching.next();
          reused++;
        }
      }

      if (!folder) {
        folder = parent.createFolder(folderName);
        created++;
      }

      if (folder.getName() !== folderName) {
        folder.setName(folderName);
        renamed++;
      }

      makeFolderPublic_(folder);
      const linkedText = SpreadsheetApp.newRichTextValue()
        .setText('Abrir fotos')
        .setLinkUrl(folder.getUrl())
        .build();

      sheet.getRange(index + 2, 10).setRichTextValue(linkedText);
      sheet.getRange(index + 2, 15).setValue(new Date());

    });

    sheet.getParent().toast(
      `Nuevas: ${created} · Renombradas: ${renamed} · Reutilizadas: ${reused} · Omitidas: ${skipped}`,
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
    .getRange(2, 4, lastRow - 1, 1)
    .getDisplayValues();
  const dates = sheet
    .getRange(2, 15, lastRow - 1, 1)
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
    sheet.getRange(2, 15, dates.length, 1)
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
    e.range.getColumn() === 15
  ) {
    return;
  }
  sheet.getRange(e.range.getRow(), 15)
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

  const folderUrls = getFolderUrls_(sheet, 2, lastRow - 1);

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
  migrateSchema_(sheet);
  const code = getNextCode_(sheet);
  const parent = DriveApp.getFolderById(
    SETTINGS.CATALOG_FOLDER_ID
  );
  const folderName = buildFolderName_(
    code,
    product.categoria,
    product.producto
  );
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
    product.subcategoria || '',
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
  sheet.getRange(lastRow, 11, 1, 4)
    .setNumberFormat('$ #,##0.00');
  sheet.getRange(lastRow, 15)
    .setNumberFormat('dd/MM/yyyy HH:mm');

  return {
    ok: true,
    code,
    nextCode: getNextCode_(sheet),
    folderUrl: folder.getUrl()
  };
}

function updateProduct_(product, images) {
  const code = String(product.codigo || '').trim();
  if (!/^3DB/i.test(code)) {
    throw new Error('El producto a editar no tiene un código 3DB válido.');
  }
  if (!product.categoria || !product.producto || !product.descripcion) {
    throw new Error(
      'Completá categoría, producto y descripción.'
    );
  }

  const sheet = getSheet_();
  migrateSchema_(sheet);
  const lastRow = sheet.getLastRow();
  const codes = sheet
    .getRange(2, 1, Math.max(lastRow - 1, 1), 1)
    .getDisplayValues()
    .flat()
    .map(value => String(value).trim().toUpperCase());
  const index = codes.indexOf(code.toUpperCase());
  if (index === -1) {
    throw new Error(`No se encontró ${code} en la planilla.`);
  }

  const rowNumber = index + 2;
  const parent = DriveApp.getFolderById(
    SETTINGS.CATALOG_FOLDER_ID
  );
  const currentFolderUrl = getFolderUrls_(
    sheet,
    rowNumber,
    1
  )[0];
  let folder = null;
  const folderId = extractDriveId_(currentFolderUrl);

  if (folderId) {
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (_) {
      folder = null;
    }
  }

  const folderName = buildFolderName_(
    code,
    product.categoria,
    product.producto
  );
  if (!folder) {
    const matching = parent.getFoldersByName(folderName);
    folder = matching.hasNext()
      ? matching.next()
      : parent.createFolder(folderName);
  }
  if (folder.getName() !== folderName) {
    folder.setName(folderName);
  }
  makeFolderPublic_(folder);

  const existingImageCount = getImageFiles_(folder).length;
  images.forEach((image, imageIndex) => {
    if (!image.data || !image.mimeType) return;
    const ordinal = existingImageCount + imageIndex + 1;
    const suffix = existingImageCount === 0 && imageIndex === 0
      ? '01-PRINCIPAL'
      : String(ordinal).padStart(2, '0');
    const extension = extensionFor_(image.mimeType);
    const file = folder.createFile(Utilities.newBlob(
      Utilities.base64Decode(image.data),
      image.mimeType,
      `${code}-${suffix}.${extension}`
    ));
    makeFilePublic_(file);
  });

  const row = [
    code,
    product.categoria,
    product.subcategoria || '',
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

  sheet.getRange(rowNumber, 1, 1, HEADERS.length).setValues([row]);
  const linkedText = SpreadsheetApp.newRichTextValue()
    .setText('Abrir fotos')
    .setLinkUrl(folder.getUrl())
    .build();
  sheet.getRange(rowNumber, 10).setRichTextValue(linkedText);
  sheet.getRange(rowNumber, 11, 1, 4)
    .setNumberFormat('$ #,##0.00');
  sheet.getRange(rowNumber, 15)
    .setNumberFormat('dd/MM/yyyy HH:mm');

  return {
    ok: true,
    code,
    updated: true,
    folderUrl: folder.getUrl()
  };
}

function listProducts_() {
  const sheet = getSheet_();
  migrateSchema_(sheet);
  if (sheet.getLastRow() < 2) return [];

  const columns = getColumnMap_(sheet);
  // getValues conserva 6000 como número. getDisplayValues podía convertir
  // "$6,000.00" en 6 según la configuración regional.
  const values = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length)
    .getValues();
  return values
    .map(row => {
      const code = String(row[columns.codigo] || '').trim();
      return {
        codigo: code,
        categoria: String(row[columns.categoria] || ''),
        subcategoria: String(row[columns.subcategoria] || ''),
        producto: String(row[columns.producto] || '') || code,
        cantidadPack:
          Number(row[columns.unidadPack]) || 1,
        descripcion: String(row[columns.descripcion] || ''),
        material: String(row[columns.material] || ''),
        tamano: String(row[columns.tamano] || ''),
        stl: String(row[columns.stl] || ''),
        // Las fotos se solicitan recién cuando una tarjeta entra en pantalla
        // o se abre el detalle. Esto evita recorrer más de 100 carpetas aquí.
        imagenes: [],
        fotoPrincipal: '',
        precioCosto: parseMoney_(row[columns.precioCosto]),
        beneficio: parseDecimal_(
          row[columns.beneficio],
          1.2
        ),
        precioSugerido: parseMoney_(
          row[columns.precioSugerido]
        ),
        precioVenta: parseMoney_(row[columns.precioVenta]),
        fechaActualizacion:
          row[columns.fechaActualizacion] instanceof Date
            ? row[columns.fechaActualizacion].toISOString()
            : String(row[columns.fechaActualizacion] || '')
      };
    })
    .filter(product => /^3DB/i.test(product.codigo));
}

function getSheet_() {
  const spreadsheet = SpreadsheetApp.openById(
    SETTINGS.SPREADSHEET_ID
  );
  return spreadsheet.getSheetByName(SETTINGS.SHEET_NAME) ||
    spreadsheet.insertSheet(SETTINGS.SHEET_NAME);
}

function migrateSchema_(sheet) {
  const currentHeaders = sheet
    .getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 4))
    .getDisplayValues()[0]
    .map(value => String(value).trim());

  // La tabla anterior tenía Producto en C. Insertar una columna conserva
  // todos los datos y fórmulas existentes.
  if (
    currentHeaders[2] !== 'Sub categoría' &&
    currentHeaders[2] !== 'Subcategoría' &&
    currentHeaders[2] === 'Producto'
  ) {
    sheet.insertColumnAfter(2);
  }

  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
}

function getColumnMap_(sheet) {
  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getDisplayValues()[0];
  const normalized = headers.map(normalizeHeader_);

  const find = (names, fallback) => {
    for (let index = 0; index < names.length; index++) {
      const position = normalized.indexOf(
        normalizeHeader_(names[index])
      );
      if (position !== -1) return position;
    }
    return fallback;
  };

  return {
    codigo: find(['Código'], 0),
    categoria: find(['Categoría'], 1),
    subcategoria: find(
      ['Sub categoría', 'Subcategoría'],
      2
    ),
    producto: find(['Producto'], 3),
    unidadPack: find(
      ['Unidad/Pack', 'Unidad Pack'],
      4
    ),
    descripcion: find(['Descripción'], 5),
    material: find(['Material'], 6),
    tamano: find(['Tamaño'], 7),
    stl: find(['STL'], 8),
    fotos: find(['FOTOS', 'Fotos'], 9),
    precioCosto: find(['Precio de costo'], 10),
    beneficio: find(['Beneficio'], 11),
    precioSugerido: find(['Precio sugerido'], 12),
    precioVenta: find(['PRECIO VENTA', 'Precio venta'], 13),
    fechaActualizacion: find(
      ['Fecha actualización'],
      14
    )
  };
}

function normalizeHeader_(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9]/g, '')
    .toLowerCase();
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

function getProductImageUrls_(folderUrl) {
  const folderId = extractDriveId_(folderUrl);
  if (!folderId) return [];
  try {
    const folder = DriveApp.getFolderById(folderId);
    const files = getImageFiles_(folder);
    return files.map(file => driveImageUrl_(file.getId()));
  } catch (_) {
    return [];
  }
}

function getProductImagesByCode_(requestedCode) {
  const code = String(requestedCode || '').trim().toUpperCase();
  if (!/^3DB/.test(code)) return [];

  const cache = CacheService.getScriptCache();
  const cacheKey = `product-images-${code}`;
  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (_) {}
  }

  const sheet = getSheet_();
  migrateSchema_(sheet);
  if (sheet.getLastRow() < 2) return [];

  const codes = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, 1)
    .getDisplayValues()
    .flat()
    .map(value => String(value).trim().toUpperCase());
  const index = codes.indexOf(code);
  if (index === -1) return [];

  const folderUrl = getFolderUrls_(sheet, index + 2, 1)[0];
  const images = getProductImageUrls_(folderUrl);
  cache.put(cacheKey, JSON.stringify(images), 120);
  return images;
}

function getImageFiles_(folder) {
  const files = [];
  const iterator = folder.getFiles();
  while (iterator.hasNext()) {
    const file = iterator.next();
    const mimeType = String(file.getMimeType()).toLowerCase();
    const fileName = String(file.getName()).toLowerCase();
    if (
      mimeType.indexOf('image/') === 0 ||
      /\.(jpe?g|png|webp|gif|heic|heif|avif|bmp)$/i.test(fileName)
    ) {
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

function getFolderUrls_(sheet, startRow, rowCount, photoColumn) {
  if (rowCount < 1) return [];
  const range = sheet.getRange(
    startRow,
    photoColumn || 10,
    rowCount,
    1
  );
  const richValues = range.getRichTextValues();
  const plainValues = range.getDisplayValues();

  return richValues.map((row, index) => {
    const richText = row[0];
    let link = richText ? richText.getLinkUrl() : '';

    // También admite enlaces aplicados solo a una parte del texto.
    if (!link && richText) {
      const runs = richText.getRuns();
      for (let runIndex = 0; runIndex < runs.length; runIndex++) {
        const runLink = runs[runIndex].getLinkUrl();
        if (runLink) {
          link = runLink;
          break;
        }
      }
    }

    // Y admite celdas creadas con =HYPERLINK("url"; "Abrir fotos").
    if (!link) {
      const formula = range.getCell(index + 1, 1).getFormula();
      const formulaMatch = String(formula).match(
        /HYPERLINK\(\s*["']([^"']+)["']/i
      );
      if (formulaMatch) link = formulaMatch[1];
    }

    return String(link || plainValues[index][0] || '').trim();
  });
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

function buildFolderName_(code, category, productName) {
  return sanitize_(
    `${code} - ${category} - ${productName}`
  );
}

function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
