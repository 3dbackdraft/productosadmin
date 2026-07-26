const SETTINGS = {
  // Copiar el ID de la URL de la planilla:
  // https://docs.google.com/spreadsheets/d/ESTE_ES_EL_ID/edit
  SPREADSHEET_ID: 'PEGAR_ID_DE_LA_PLANILLA',
  SHEET_NAME: 'Productos',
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
  if (SETTINGS.SPREADSHEET_ID === 'PEGAR_ID_DE_LA_PLANILLA') {
    throw new Error('Configurá SPREADSHEET_ID en Apps Script.');
  }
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
function extensionFor_(mime) { return ({'image/jpeg':'jpg','image/png':'png','image/webp':'webp','image/gif':'gif'})[mime] || 'jpg'; }
function parseMoney_(value) { return Number(String(value||'0').replace(/[^\d,-]/g,'').replace(/\./g,'').replace(',','.')) || 0; }
function sanitize_(value) { return String(value).replace(/[\\/:*?"<>|#%{}]/g,'-').replace(/\s+/g,' ').trim(); }
function json_(data) { return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON); }
