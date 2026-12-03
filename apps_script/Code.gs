/**
 * Журнал перевірок курсових робіт.
 * Приймає POST із вебсторінки, зберігає файли в папку Google Drive
 * і додає рядок у Google Таблицю.
 *
 * Перший запуск: виконайте функцію setup() (Run → setup) — вона створить
 * папку «Перевірка курсових» і таблицю «Журнал перевірок курсових».
 */

const FOLDER_NAME = 'Перевірка курсових';
const SHEET_NAME = 'Журнал перевірок курсових';
const HEADERS = ['Дата', 'ПІБ', 'Група', 'Файл', 'Помилок', 'Зауважень',
                 'Систематичні порушення', 'Оригінал', 'З коментарями', 'Звіт',
                 'Скрипт оцінив вірно? (так/ні)', 'Коментар викладача'];

function setup() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('FOLDER_ID');
  if (!folderId) {
    folderId = DriveApp.createFolder(FOLDER_NAME).getId();
    props.setProperty('FOLDER_ID', folderId);
  }
  let sheetId = props.getProperty('SHEET_ID');
  if (!sheetId) {
    const ss = SpreadsheetApp.create(SHEET_NAME);
    const sh = ss.getSheets()[0];
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheetId = ss.getId();
    props.setProperty('SHEET_ID', sheetId);
    DriveApp.getFileById(sheetId).moveTo(DriveApp.getFolderById(folderId));
  }
  Logger.log('Папка: https://drive.google.com/drive/folders/' + folderId);
  Logger.log('Таблиця: https://docs.google.com/spreadsheets/d/' + sheetId);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const props = PropertiesService.getScriptProperties();
    const root = DriveApp.getFolderById(props.getProperty('FOLDER_ID'));
    const stamp = Utilities.formatDate(new Date(), 'Europe/Kyiv', 'yyyy-MM-dd HH:mm:ss');
    const who = [d.group, d.name].filter(String).join(' ').trim() || 'анонімно';
    const sub = root.createFolder(stamp.replace(/:/g, '-') + ' ' + who);
    const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    const base = String(d.filename || 'robota.docx').replace(/\.docx$/i, '');
    const orig = sub.createFile(Utilities.newBlob(Utilities.base64Decode(d.original), mime, base + '.docx'));
    const ann = sub.createFile(Utilities.newBlob(Utilities.base64Decode(d.annotated), mime, base + '_перевірено.docx'));
    const rep = sub.createFile(Utilities.newBlob(d.report || '', 'text/markdown', base + '_звіт.md'));
    const sh = SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getSheets()[0];
    sh.appendRow([stamp, d.name || '', d.group || '', d.filename || '', d.errors, d.warnings,
                  d.systemic || '', orig.getUrl(), ann.getUrl(), rep.getUrl(), '', '']);
    return ContentService.createTextOutput(JSON.stringify({ok: true})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok: false, error: String(err)})).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
