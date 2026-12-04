const SHEET_NAME = 'Database';
const FOLDER_NAME = 'CheckTrader_Cloud';
const BACKUP_FOLDER_NAME = 'Backups';
const DB_FILE_NAME = 'checktrader_db.json';
const MAX_DAILY_BACKUPS = 30;

const PROP_FILE_ID = 'CHECKTRADER_DB_FILE_ID';
const PROP_FOLDER_ID = 'CHECKTRADER_FOLDER_ID';
const PROP_BACKUP_FOLDER_ID = 'CHECKTRADER_BACKUP_FOLDER_ID';

/**
 * Execute esta função manualmente UMA VEZ no editor do Apps Script
 * para autorizar o acesso ao Google Drive e migrar os dados de Database!A1.
 */
function autorizarEMigrar() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const file = getOrCreateDbFile_(true);
    const content = file.getBlob().getDataAsString('UTF-8') || '{}';
    let parsed = {};
    try {
      parsed = JSON.parse(content);
    } catch (err) {
      parsed = {};
    }

    const tradesCount = Array.isArray(parsed.trades) ? parsed.trades.length : 0;
    const sessionsCount = parsed.sessions && typeof parsed.sessions === 'object'
      ? Object.keys(parsed.sessions).length
      : 0;
    const kb = (content.length / 1024).toFixed(2);
    const info = tradesCount + ' trades, ' + sessionsCount + ' sessões, ' + kb + ' KB';

    updateSheetStatus_(file, parsed, content.length, 'Migrado / Pronto (Google Drive)');
    Logger.log('OK! Arquivo pronto no Google Drive: ' + file.getUrl() + ' (' + info + ')');
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

function doGet(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const file = getOrCreateDbFile_(true);
    const output = file.getBlob().getDataAsString('UTF-8');
    const clean = output && output.trim() ? output : '{}';
    return jsonResponse_(clean, true);
  } catch (err) {
    return jsonResponse_({
      status: 'error',
      message: 'Erro ao ler dados do Drive: ' + (err && err.message ? err.message : String(err))
    });
  } finally {
    try { lock.releaseLock(); } catch (err2) {}
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (!e || !e.postData || typeof e.postData.contents !== 'string') {
      return jsonResponse_({
        status: 'error',
        message: 'Requisição sem conteúdo JSON válido.'
      });
    }

    const payload = e.postData.contents;
    let parsed;
    try {
      parsed = JSON.parse(payload);
    } catch (parseErr) {
      return jsonResponse_({
        status: 'error',
        message: 'JSON malformado recebido no servidor.'
      });
    }

    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed) || !Array.isArray(parsed.trades)) {
      return jsonResponse_({
        status: 'error',
        message: 'Estrutura de dados inválida (esperado objeto CheckTrader com lista de trades).'
      });
    }

    const file = getOrCreateDbFile_(true);

    // Salva o snapshot diário do estado anterior antes de sobrescrever com o novo JSON
    try {
      createDailyBackupIfNeeded_(file);
    } catch (backupErr) {
      Logger.log('Aviso no backup diário: ' + backupErr);
    }

    file.setContent(payload);

    try {
      updateSheetStatus_(file, parsed, payload.length, 'Sincronizado (Google Drive)');
    } catch (statusErr) {
      Logger.log('Aviso ao atualizar painel C1:D7: ' + statusErr);
    }

    return jsonResponse_({
      status: 'success',
      savedAt: new Date().toISOString(),
      bytes: payload.length,
      trades: parsed.trades.length,
      storage: 'google-drive'
    });
  } catch (err) {
    return jsonResponse_({
      status: 'error',
      message: 'Erro ao salvar no Drive: ' + (err && err.message ? err.message : String(err))
    });
  } finally {
    try { lock.releaseLock(); } catch (err2) {}
  }
}

function jsonResponse_(data, alreadyString) {
  const text = alreadyString ? String(data || '{}') : JSON.stringify(data);
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateFolder_(name, parentFolder, propKey) {
  const props = PropertiesService.getScriptProperties();
  if (propKey) {
    const savedId = props.getProperty(propKey);
    if (savedId) {
      try {
        const existing = DriveApp.getFolderById(savedId);
        if (existing && !existing.isTrashed()) {
          return existing;
        }
      } catch (err) {}
    }
  }

  const it = parentFolder
    ? parentFolder.getFoldersByName(name)
    : DriveApp.getFoldersByName(name);
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed()) {
      if (propKey) props.setProperty(propKey, f.getId());
      return f;
    }
  }

  const created = parentFolder
    ? parentFolder.createFolder(name)
    : DriveApp.createFolder(name);
  if (propKey) props.setProperty(propKey, created.getId());
  return created;
}

function getOrCreateDbFile_(allowMigration) {
  const props = PropertiesService.getScriptProperties();
  const savedFileId = props.getProperty(PROP_FILE_ID);
  if (savedFileId) {
    try {
      const existing = DriveApp.getFileById(savedFileId);
      if (existing && !existing.isTrashed()) {
        return existing;
      }
    } catch (err) {}
  }

  const folder = getOrCreateFolder_(FOLDER_NAME, null, PROP_FOLDER_ID);
  const it = folder.getFilesByName(DB_FILE_NAME);
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed()) {
      props.setProperty(PROP_FILE_ID, f.getId());
      return f;
    }
  }

  const legacy = allowMigration ? readLegacySheetA1_() : null;
  const initialContent = legacy || '{}';
  const created = folder.createFile(DB_FILE_NAME, initialContent, MimeType.PLAIN_TEXT);
  props.setProperty(PROP_FILE_ID, created.getId());

  if (legacy) {
    try {
      const backupFolder = getOrCreateFolder_(BACKUP_FOLDER_NAME, folder, PROP_BACKUP_FOLDER_ID);
      const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
      backupFolder.createFile('backup_migracao_' + stamp + '.json', legacy, MimeType.PLAIN_TEXT);
    } catch (err) {
      Logger.log('Aviso ao gravar backup de migração: ' + err);
    }
  }

  return created;
}

function readLegacySheetA1_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss ? ss.getSheetByName(SHEET_NAME) : null;
    if (!sheet) return null;
    const raw = sheet.getRange('A1').getValue();
    if (typeof raw !== 'string') return null;
    const trimmed = raw.trim();
    if (!trimmed || trimmed === '{}') return null;
    const parsed = JSON.parse(trimmed);
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
    return trimmed;
  } catch (err) {
    return null;
  }
}

function createDailyBackupIfNeeded_(dbFile) {
  const current = dbFile.getBlob().getDataAsString('UTF-8');
  if (!current || current.trim().length <= 2) return;

  const folder = getOrCreateFolder_(FOLDER_NAME, null, PROP_FOLDER_ID);
  const backupFolder = getOrCreateFolder_(BACKUP_FOLDER_NAME, folder, PROP_BACKUP_FOLDER_ID);
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const backupName = 'backup_' + today + '.json';

  const existingIt = backupFolder.getFilesByName(backupName);
  let exists = false;
  while (existingIt.hasNext()) {
    if (!existingIt.next().isTrashed()) {
      exists = true;
      break;
    }
  }

  if (!exists) {
    backupFolder.createFile(backupName, current, MimeType.PLAIN_TEXT);
  }

  const dailyFiles = [];
  const allIt = backupFolder.getFiles();
  while (allIt.hasNext()) {
    const f = allIt.next();
    if (!f.isTrashed() && /^backup_\d{4}-\d{2}-\d{2}\.json$/.test(f.getName())) {
      dailyFiles.push(f);
    }
  }

  if (dailyFiles.length > MAX_DAILY_BACKUPS) {
    dailyFiles.sort(function(a, b) {
      return a.getName().localeCompare(b.getName());
    });
    while (dailyFiles.length > MAX_DAILY_BACKUPS) {
      const oldest = dailyFiles.shift();
      oldest.setTrashed(true);
    }
  }
}

function updateSheetStatus_(file, parsed, bytes, statusText) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss ? ss.getSheetByName(SHEET_NAME) : null;
  if (!sheet) return;

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  const tradesCount = parsed && Array.isArray(parsed.trades) ? parsed.trades.length : 0;
  const cashCount = parsed && Array.isArray(parsed.cashflows) ? parsed.cashflows.length : 0;
  const sessionsCount = parsed && parsed.sessions && typeof parsed.sessions === 'object'
    ? Object.keys(parsed.sessions).length
    : 0;
  const sizeText = (bytes / 1024).toFixed(2) + ' KB (sem limite de 50 KB)';

  sheet.getRange('C1:D7').setValues([
    ['Status da Nuvem', statusText],
    ['Última sincronização', nowStr],
    ['Total de trades', tradesCount],
    ['Saques / aportes', cashCount],
    ['Sessões (Pré/Pós)', sessionsCount],
    ['Tamanho do JSON', sizeText],
    ['Arquivo no Drive', file.getUrl()]
  ]);
}
