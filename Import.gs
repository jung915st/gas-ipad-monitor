// Import.gs — 讀取匯入資料夾：SudoMDM「匯出至 Excel」（備案）、AirWave 的 AP 清單與用戶端清單（充電車位置）

const TMP_PREFIX = '~暫存-';

function knownLabels_(cfg) {
  return readCarts_().map(c => c.label).concat(splitList_(cfg['排除標籤']), ['教師機', '學生機']);
}

// 回傳處理結果文字陣列
function importFromFolder_() {
  // 選單「立即檢查」和 15 分鐘排程可能同時跑，用文件鎖避免同一個檔案被讀兩次
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) return ['另一個匯入正在進行，請稍後再看接收紀錄'];
  try {
    return importFromFolderLocked_();
  } finally {
    lock.releaseLock();
  }
}

function importFromFolderLocked_() {
  const cfg = readSettings_();
  if (!cfg['匯入資料夾ID']) return [];
  const folder = DriveApp.getFolderById(cfg['匯入資料夾ID']);
  const subs = folder.getFoldersByName(IMPORTED_SUBFOLDER);
  const done = subs.hasNext() ? subs.next() : folder.createFolder(IMPORTED_SUBFOLDER);
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort((a, b) => a.getDateCreated() - b.getDateCreated()); // 舊的先匯入
  const results = [];
  files.forEach(f => {
    const name = f.getName();
    if (name.indexOf(TMP_PREFIX) === 0) { f.setTrashed(true); return; }
    let values = null;
    try {
      values = readSpreadsheetValues_(f, folder);
    } catch (e) {
      results.push(name + '：無法讀取（' + (e && e.message || e) + '）');
      logIngest_('手動匯出', 0, false, name + ' 無法讀取');
      f.moveTo(done);
      return;
    }
    if (!values) return; // 不是試算表檔案，略過
    const aw = parseAirwave(values);
    if (aw) {
      const r = importAirwave_(aw, name);
      if (r.retry) { results.push(name + '：' + r.note); return; } // 留在資料夾，下次再試
      results.push(name + '：' + r.note);
      logIngest_('AirWave', aw.kind === 'aps' ? aw.aps.length : aw.clients.length, r.ok, name + ' ' + r.note);
      f.moveTo(done);
      return;
    }
    const parsed = parseExportRows(values, knownLabels_(cfg));
    if (parsed.error) {
      results.push(name + '：' + parsed.error);
      logIngest_('手動匯出', 0, false, name + ' ' + parsed.error);
      f.setName('（未匯入）' + name);
      f.moveTo(done);
      return;
    }
    const n = ingest_(parsed.devices, 'excel', { full: true, note: name });
    results.push(name + '：匯入 ' + parsed.devices.length + ' 台');
    f.moveTo(done);
    return n;
  });
  return results;
}

function readSpreadsheetValues_(f, folder) {
  const name = f.getName();
  const mime = f.getMimeType();
  if (mime === MimeType.GOOGLE_SHEETS) return SpreadsheetApp.openById(f.getId()).getSheets()[0].getDataRange().getValues();
  if (/\.csv$/i.test(name) || mime === MimeType.CSV) return Utilities.parseCsv(f.getBlob().getDataAsString('UTF-8'));
  if (/\.xlsx?$/i.test(name) || mime === MimeType.MICROSOFT_EXCEL || mime === MimeType.MICROSOFT_EXCEL_LEGACY) {
    // 用 Drive 進階服務把 Excel 轉成暫存的 Google 試算表再讀
    const tmp = Drive.Files.create({ name: TMP_PREFIX + name, mimeType: MimeType.GOOGLE_SHEETS, parents: [folder.getId()] }, f.getBlob());
    try {
      return SpreadsheetApp.openById(tmp.id).getSheets()[0].getDataRange().getValues();
    } finally {
      DriveApp.getFileById(tmp.id).setTrashed(true);
    }
  }
  return null;
}
