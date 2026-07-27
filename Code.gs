const SETTINGS = {
  SPREADSHEET_ID: '15VR06OYW5I0cEFyFP1fVxZF6WuQ-SB5d6W4AKyYJM5o',
  SHEET_NAME: 'PRODUCTOS',
  CATALOG_FOLDER_ID: '1FImExDE_nqe3pomqnLNSrzmQ0sAqaETG',
  CODE_PREFIX: '3DB-',
  DEFAULT_LEAD_TIME: '3 días'
};

const HEADERS = [
  'Código','Categoría','Producto','Unidad/Pack','Unidades por pack','Material',
  'Tamaño','STL','FOTOS','Precio de costo','Beneficio','Precio sugerido',
  'PRECIO VENTA','Descripción','Foto principal','Estado','Destacado',
  'Fecha actualización'
];

function doGet(e) {
  try {
    const action = String((e.parameter && e.parameter.action) || 'list');
    if (action === 'nextCode') return json_({ok:true,code:getNextCode_()});
    if (action === 'health') return json_({ok:true,message:'3D Backdraft API activa'});
    return json_({ok:true,products:listProducts_()});
  } catch (error) {
    return json_({ok:false,error:error.message});
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const payload = JSON.parse((e.postData && e.postData.contents) || '{}');
    if (payload.action !== 'addProduct') throw new Error('Acción no válida.');
    return json_(addProduct_(payload.product || {}, payload.images || []));
  } catch (error) {
    return json_({ok:false,error:error.message});
  } finally {
    lock.releaseLock();
  }
}

function setup() {
  const sheet = getSheet_();
  ensureHeaders_(sheet);
  sheet.setFrozenRows(1);
  sheet.getRange(1,1,1,HEADERS.length)
    .setBackground('#60bc48').setFontWeight('bold').setFontColor('#241036');
  sheet.autoResizeColumns(1,HEADERS.length);
}

/**
 * Ejecutar una sola vez para crear las carpetas de todas las filas
 * que ya existen en PRODUCTOS y escribir sus enlaces en FOTOS.
 *
 * Si una fila ya tiene un enlace en FOTOS, no se modifica.
 * Si la carpeta ya existe en Drive, se reutiliza.
 */
function crearCarpetasParaProductosExistentes() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = getSheet_();
    ensureHeaders_(sheet);

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      SpreadsheetApp.getActive().toast(
        'No hay productos para procesar.',
        '3D Backdraft',
        5
      );
      return;
    }

    const parent = DriveApp.getFolderById(SETTINGS.CATALOG_FOLDER_ID);
    const rows = sheet
      .getRange(2, 1, lastRow - 1, HEADERS.length)
      .getDisplayValues();

    let created = 0;
    let reused = 0;
    let skipped = 0;

    rows.forEach((row, index) => {
      const sheetRow = index + 2;
      const code = String(row[0] || '').trim();
      const productName = String(row[2] || '').trim();
      const currentFolderUrl = String(row[8] || '').trim();

      if (!code || !productName) {
        skipped++;
        return;
      }

      if (currentFolderUrl) {
        skipped++;
        return;
      }

      const folderName = sanitize_(`${code} - ${productName}`);
      const matchingFolders = parent.getFoldersByName(folderName);
      let productFolder;

      if (matchingFolders.hasNext()) {
        productFolder = matchingFolders.next();
        reused++;
      } else {
        productFolder = parent.createFolder(folderName);
        created++;
      }

      try {
        productFolder.setSharing(
          DriveApp.Access.ANYONE_WITH_LINK,
          DriveApp.Permission.VIEW
        );
      } catch (_) {
        // Algunas cuentas administradas no permiten enlaces públicos.
      }

      const linkedText = SpreadsheetApp.newRichTextValue()
        .setText('Abrir fotos')
        .setLinkUrl(productFolder.getUrl())
        .build();

      sheet.getRange(sheetRow, 9).setRichTextValue(linkedText);
    });

    SpreadsheetApp.getActive().toast(
      `Creadas: ${created} · Reutilizadas: ${reused} · Omitidas: ${skipped}`,
      'Carpetas procesadas',
      10
    );
  } finally {
    lock.releaseLock();
  }
}

/**
 * Revisa las carpetas vinculadas en FOTOS y completa Foto principal.
 * Prioriza un archivo cuyo nombre contenga "01-PRINCIPAL"; si no existe,
 * utiliza la primera imagen por orden alfabético.
 */
function sincronizarFotosPrincipales() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = getSheet_();
    ensureHeaders_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const rows = sheet
      .getRange(2, 1, lastRow - 1, HEADERS.length)
      .getDisplayValues();

    let updated = 0;

    rows.forEach((row, index) => {
      const folderUrl = String(row[8] || '').trim();
      if (!folderUrl) return;

      const folderId = extractDriveId_(folderUrl);
      if (!folderId) return;

      let folder;
      try {
        folder = DriveApp.getFolderById(folderId);
      } catch (_) {
        return;
      }

      const files = [];
      const iterator = folder.getFiles();

      while (iterator.hasNext()) {
        const file = iterator.next();
        if (String(file.getMimeType()).indexOf('image/') === 0) {
          files.push(file);
        }
      }

      if (!files.length) return;

      files.sort((a, b) => {
        const aName = a.getName().toUpperCase();
        const bName = b.getName().toUpperCase();
        const aPrincipal = aName.indexOf('01-PRINCIPAL') !== -1 ? 0 : 1;
        const bPrincipal = bName.indexOf('01-PRINCIPAL') !== -1 ? 0 : 1;
        return aPrincipal - bPrincipal || aName.localeCompare(bName);
      });

      const principal = files[0];
      try {
        principal.setSharing(
          DriveApp.Access.ANYONE_WITH_LINK,
          DriveApp.Permission.VIEW
        );
      } catch (_) {
        // Algunas cuentas administradas no permiten enlaces públicos.
      }

      sheet.getRange(index + 2, 15).setValue(principal.getUrl());
      updated++;
    });

    sheet.getParent().toast(
      `Fotos principales actualizadas: ${updated}`,
      'Catálogo',
      8
    );
  } finally {
    lock.releaseLock();
  }
}

/**
 * Ejecutar una sola vez si se desea revisar las carpetas cada hora.
 */
function instalarSincronizacionAutomatica() {
  ScriptApp.getProjectTriggers()
    .filter(trigger =>
      trigger.getHandlerFunction() === 'sincronizarFotosPrincipales'
    )
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));

  ScriptApp.newTrigger('sincronizarFotosPrincipales')
    .timeBased()
    .everyHours(1)
    .create();

  SpreadsheetApp.openById(SETTINGS.SPREADSHEET_ID).toast(
    'Sincronización automática instalada.',
    'Catálogo',
    8
  );
}

function addProduct_(product, images) {
  if (!product.categoria || !product.producto || !product.descripcion) {
    throw new Error('Completá categoría, producto y descripción.');
  }
  const sheet = getSheet_();
  ensureHeaders_(sheet);
  const code = getNextCode_(sheet);
  const parent = DriveApp.getFolderById(SETTINGS.CATALOG_FOLDER_ID);
  const folderName = sanitize_(`${code} - ${product.producto}`);
  const folders = parent.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : parent.createFolder(folderName);
  let principalUrl = '';

  images.forEach((image,index)=>{
    if (!image.data || !image.mimeType) return;
    const suffix = index === 0 ? '01-PRINCIPAL' : String(index+1).padStart(2,'0');
    const extension = extensionFor_(image.mimeType);
    const blob = Utilities.newBlob(
      Utilities.base64Decode(image.data),
      image.mimeType,
      `${code}-${suffix}.${extension}`
    );
    const file = folder.createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (_) {
      // Algunas cuentas administradas no permiten compartir públicamente.
    }
    if (index === 0) principalUrl = file.getUrl();
  });

  const row = [
    code,product.categoria,product.producto,Number(product.cantidadPack)||1,
    '',product.material||'PLA',product.tamano||'',product.stl||'',
    folder.getUrl(),Number(product.precioCosto)||0,Number(product.beneficio)||1.2,
    Number(product.precioSugerido)||0,Number(product.precioVenta)||0,
    product.descripcion,principalUrl,product.estado||'Disponible',
    Boolean(product.destacado),new Date()
  ];
  sheet.appendRow(row);
  const lastRow = sheet.getLastRow();
  sheet.getRange(lastRow,10,1,4).setNumberFormat('$ #,##0.00');
  return {ok:true,code,nextCode:getNextCode_(sheet),folderUrl:folder.getUrl()};
}

function listProducts_() {
  const sheet = getSheet_();
  ensureHeaders_(sheet);
  if (sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(2,1,sheet.getLastRow()-1,HEADERS.length).getDisplayValues();
  return values.filter(row=>row[0] && row[15] !== 'Oculto').map(row=>({
    codigo:row[0],categoria:row[1],producto:row[2],cantidadPack:row[3],
    material:row[5],tamano:row[6],stl:row[7],fotos:row[8],
    precioCosto:parseMoney_(row[9]),beneficio:row[10],
    precioSugerido:parseMoney_(row[11]),precioVenta:parseMoney_(row[12]),
    descripcion:row[13],fotoPrincipal:driveImageUrl_(row[14]),estado:row[15],
    destacado:String(row[16]).toLowerCase()==='true'
  }));
}

function getSheet_() {
  const spreadsheet = SpreadsheetApp.openById(SETTINGS.SPREADSHEET_ID);
  return spreadsheet.getSheetByName(SETTINGS.SHEET_NAME) ||
    spreadsheet.insertSheet(SETTINGS.SHEET_NAME);
}

function ensureHeaders_(sheet) {
  if (sheet.getLastColumn() === 0) sheet.getRange(1,1,1,HEADERS.length).setValues([HEADERS]);
  const current = sheet.getRange(1,1,1,Math.max(sheet.getLastColumn(),HEADERS.length)).getDisplayValues()[0];
  HEADERS.forEach((header,index)=>{
    if (current[index] !== header) sheet.getRange(1,index+1).setValue(header);
  });
}

function getNextCode_(providedSheet) {
  const sheet = providedSheet || getSheet_();
  if (sheet.getLastRow() < 2) return `${SETTINGS.CODE_PREFIX}001`;
  const codes = sheet.getRange(2,1,sheet.getLastRow()-1,1).getDisplayValues().flat();
  const max = codes.reduce((value,code)=>{
    const match = String(code).match(/(\d+)$/);
    return Math.max(value,match ? Number(match[1]) : 0);
  },0);
  return `${SETTINGS.CODE_PREFIX}${String(max+1).padStart(3,'0')}`;
}

function driveImageUrl_(url) {
  const match = String(url||'').match(/[-\w]{25,}/);
  return match ? `https://drive.google.com/thumbnail?id=${match[0]}&sz=w1200` : '';
}
function extractDriveId_(url) {
  const match = String(url || '').match(/[-\w]{25,}/);
  return match ? match[0] : '';
}
function extensionFor_(mime) { return ({'image/jpeg':'jpg','image/png':'png','image/webp':'webp','image/gif':'gif'})[mime] || 'jpg'; }
function parseMoney_(value) { return Number(String(value||'0').replace(/[^\d,-]/g,'').replace(/\./g,'').replace(',','.')) || 0; }
function sanitize_(value) { return String(value).replace(/[\\/:*?"<>|#%{}]/g,'-').replace(/\s+/g,' ').trim(); }
function json_(data) { return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON); }
