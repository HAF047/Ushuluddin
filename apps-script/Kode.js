const SPREADSHEET_ID = 'GANTI_DENGAN_ID_SPREADSHEET_KAMU';
const SHEET_SETTINGS = 'Settings';
const SHEET_DARS_INDEX = 'DarsIndex';
const SHEET_LOG = 'Log';
const SHEET_SPEEDRUN = 'SpeedRunScores';
const CACHE_KEY_INITIAL = 'sadiyah_initial_data_v4';
const CACHE_TTL_SEC = 21600; // 6 jam cache server

function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Index');
  template.initialDars = (e && e.parameter && e.parameter.dars) ? e.parameter.dars : '';
  return template.evaluate()
    .setTitle('Ushuluddin Quiz')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    var contents = (e && e.postData && e.postData.contents) ? JSON.parse(e.postData.contents) : {};
    var action = contents.action;
    var p = contents.payload || {};
    var result = null;

    if (action === 'getInitialData') result = getInitialData();
    else if (action === 'getDarsCards') result = getDarsCards(p.darsId);
    else if (action === 'getQuizQueue') result = getQuizQueue(p.darsIds, p.mode, p.dueOnly);
    else if (action === 'getWeakCardsQueue') result = getWeakCardsQueue();
    else if (action === 'getCardsByLevelQueue') result = getCardsByLevelQueue(p.levels, p.kitabName, p.darsId);
    else if (action === 'recordAttempt') result = recordAttempt(p.darsId, p.cardId, p.quality, p.mode);
    else if (action === 'createDars') result = createDars(p.darsObj);
    else if (action === 'updateDarsInfo') result = updateDarsInfo(p.darsObj);
    else if (action === 'deleteDars') result = deleteDars(p.darsId);
    else if (action === 'saveNewCard') result = saveNewCard(p.darsId, p.cardObj);
    else if (action === 'updateCard') result = updateCard(p.darsId, p.cardObj);
    else if (action === 'deleteCard') result = deleteCard(p.darsId, p.cardId);
    else if (action === 'saveBulkCards') result = saveBulkCards(p.darsId, p.cardsArray);
    else if (action === 'batchCreateDarsWithCards') result = batchCreateDarsWithCards(p.kitabName, p.darsList);
    else if (action === 'saveSettings') result = saveSettings(p.name, p.dateStr, p.geminiApiKey, p.welcomeText);
    else if (action === 'saveSpeedRunScore') result = saveSpeedRunScore(p.scoreObj);
    else if (action === 'getSpeedRunLeaderboard') result = getSpeedRunLeaderboard();
    else if (action === 'resetSpeedRunScores') result = resetSpeedRunScores();
    else if (action === 'askAiChat') result = askAiChat(p.history, p.cardContext);
    else if (action === 'saveCardExplanation') result = saveCardExplanation(p.darsId, p.cardId, p.explanation);
    else if (action === 'moveCard') result = moveCard(p.fromDarsId, p.toDarsId, p.cardId);
    else if (action === 'deleteKitab') result = deleteKitab(p.kitabName);
    else if (action === 'searchAllCards') result = searchAllCards(p.query);

    return ContentService.createTextOutput(JSON.stringify({ ok: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function isCardDue_(nextReviewVal, now) {
  if (!nextReviewVal) return true;
  const dt = new Date(nextReviewVal);
  if (isNaN(dt.getTime())) return true;
  now = now || new Date();
  const todayEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);
  return dt <= todayEnd;
}

function invalidateCache_() {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove(CACHE_KEY_INITIAL);
    cache.remove(CACHE_KEY_INITIAL + '_count');
    for (let c = 0; c < 20; c++) cache.remove(CACHE_KEY_INITIAL + '_' + c);
  } catch (e) {}
}

function getCachedInitialPayload_() {
  try {
    const cache = CacheService.getScriptCache();
    const countStr = cache.get(CACHE_KEY_INITIAL + '_count');
    if (countStr) {
      const count = parseInt(countStr) || 0;
      let fullJson = '';
      for (let i = 0; i < count; i++) {
        const part = cache.get(CACHE_KEY_INITIAL + '_' + i);
        if (!part) return null;
        fullJson += part;
      }
      return JSON.parse(fullJson);
    }
    const single = cache.get(CACHE_KEY_INITIAL);
    if (single) return JSON.parse(single);
  } catch (e) {}
  return null;
}

function setCachedInitialPayload_(payloadObj) {
  try {
    const cache = CacheService.getScriptCache();
    const jsonStr = JSON.stringify(payloadObj);
    const CHUNK_SIZE = 95000;
    if (jsonStr.length <= CHUNK_SIZE) {
      cache.put(CACHE_KEY_INITIAL, jsonStr, CACHE_TTL_SEC);
      cache.remove(CACHE_KEY_INITIAL + '_count');
    } else {
      const numChunks = Math.ceil(jsonStr.length / CHUNK_SIZE);
      cache.put(CACHE_KEY_INITIAL + '_count', numChunks.toString(), CACHE_TTL_SEC);
      for (let i = 0; i < numChunks; i++) {
        const chunk = jsonStr.substring(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
        cache.put(CACHE_KEY_INITIAL + '_' + i, chunk, CACHE_TTL_SEC);
      }
    }
  } catch (e) {}
}

function setupDatabase() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  var s = ss.getSheetByName(SHEET_SETTINGS);
  if (!s) s = ss.insertSheet(SHEET_SETTINGS);
  s.getRange(1, 1, 1, 2).setValues([["TargetName", "TargetDate"]]);
  if (s.getLastRow() < 2) {
    s.appendRow(["Ujian Akhir Semester", new Date(Date.now() + 14 * 86400000).toISOString()]);
  }

  var idx = ss.getSheetByName(SHEET_DARS_INDEX);
  if (!idx) idx = ss.insertSheet(SHEET_DARS_INDEX);
  idx.getRange(1, 1, 1, 8).setValues([["ID", "Kitab", "Bab", "Judul", "NotionLink", "SheetName", "CreatedAt", "TimerSec"]]);

  var log = ss.getSheetByName(SHEET_LOG);
  if (!log) log = ss.insertSheet(SHEET_LOG);
  log.getRange(1, 1, 1, 7).setValues([["Timestamp", "DarsID", "CardID", "Type", "Quality", "Correct", "Mode"]]);

  var sr = ss.getSheetByName(SHEET_SPEEDRUN);
  if (!sr) sr = ss.insertSheet(SHEET_SPEEDRUN);
  sr.getRange(1, 1, 1, 6).setValues([["Timestamp", "Kitab", "DurationSec", "Score", "TotalAnswered", "SpeedPcm"]]);

  var def = ss.getSheetByName("Sheet1");
  if (def && def.getLastRow() === 0) {
    try { ss.deleteSheet(def); } catch (err) {}
  }

  if (idx.getLastRow() < 2) seedDummyData_();
}

function initDB() {
  setupDatabase();
}

function seedDummyData_() {
  var d1 = createDars({ kitab: "Safinatun Najah", bab: "Thoharoh", judul: "Pertemuan 1 - Pengertian Air dan Najis", notionLink: "" });
  saveBulkCards(d1.id, [
    { id: genId_(), type: "flashcard", question: "Apa pengertian air mutlaq?", answer: "Air yang suci mensucikan, tetap pada sifat asal penciptaannya.", options: null },
    { id: genId_(), type: "pg", question: "Berikut yang termasuk najis mughalladzah adalah...", answer: "1", options: ["Air kencing", "Anjing dan babi", "Darah haid", "Bangkai ayam"] },
    { id: genId_(), type: "isian", question: "Sebutkan salah satu syarat air agar bisa disebut air mutlaq!", answer: "Tidak berubah salah satu dari bau, rasa, atau warnanya sebab bercampur benda lain.", options: null },
    { id: genId_(), type: "pg", question: "Najis mukhaffafah dapat disucikan dengan cara...", answer: "2", options: ["Dibasuh 7 kali salah satunya dengan tanah", "Diperciki air pada tempat yang terkena najis", "Dicuci sampai hilang bau, rasa, dan warnanya", "Dijemur di bawah sinar matahari"] }
  ]);

  var d2 = createDars({ kitab: "Aqidatul Awam", bab: "Sifat Wajib Allah", judul: "Pertemuan 1 - 20 Sifat Wajib", notionLink: "" });
  saveBulkCards(d2.id, [
    { id: genId_(), type: "flashcard", question: "Apa arti sifat Wujud bagi Allah?", answer: "Ada. Mustahil Allah bersifat tidak ada (Adam).", options: null },
    { id: genId_(), type: "isian", question: "Sebutkan lawan (sifat mustahil) dari sifat Qidam!", answer: "Huduts (baru atau permulaan)", options: null },
    { id: genId_(), type: "pg", question: "Sifat yang menunjukkan Allah tidak butuh kepada apapun disebut...", answer: "0", options: ["Qiyamuhu Binafsihi", "Wahdaniyah", "Baqa", "Mukhalafatu Lilhawaditsi"] }
  ]);
}

function genId_() {
  return Date.now().toString(36) + Math.random().toString(36).substring(2, 7);
}

// ==============================================
// DARS (PERTEMUAN) - CRUD
// ==============================================

function createDars(darsObj) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxSheet = ss.getSheetByName(SHEET_DARS_INDEX);
  const darsId = genId_();
  const sheetName = 'D_' + darsId;

  idxSheet.appendRow([darsId, darsObj.kitab, darsObj.bab, darsObj.judul, darsObj.notionLink || '', sheetName, new Date().toISOString(), parseInt(darsObj.timerSec) || 15]);

  const sheet = ss.insertSheet(sheetName);
  sheet.appendRow(['ID', 'Type', 'Question', 'Answer', 'OptionsJSON', 'EaseFactor', 'Interval', 'Repetitions', 'NextReview', 'LastResult', 'LastAttempt', 'CardLevel']);

  invalidateCache_();
  return { id: darsId, sheetName: sheetName };
}

function updateDarsInfo(darsObj) {
  if (!darsObj || !darsObj.id) return false;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxSheet = ss.getSheetByName(SHEET_DARS_INDEX);
  const data = idxSheet.getDataRange().getValues();
  const targetId = darsObj.id.toString().trim();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][0].toString().trim() === targetId) {
      idxSheet.getRange(i + 1, 2, 1, 4).setValues([[
        (darsObj.kitab || '').toString().trim(),
        (darsObj.bab || '').toString().trim(),
        (darsObj.judul || '').toString().trim(),
        (darsObj.notionLink || '').toString().trim()
      ]]);
      idxSheet.getRange(i + 1, 8).setValue(parseInt(darsObj.timerSec) || 15);
      SpreadsheetApp.flush();
      invalidateCache_();
      return true;
    }
  }
  return false;
}

function deleteDars(darsId) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxSheet = ss.getSheetByName(SHEET_DARS_INDEX);
  const data = idxSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === darsId.toString()) {
      const sheetName = data[i][5];
      const sheet = ss.getSheetByName(sheetName);
      if (sheet) ss.deleteSheet(sheet);
      idxSheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      invalidateCache_();
      return true;
    }
  }
  return false;
}

function batchCreateDarsWithCards(kitabName, darsArray) {
  if (!kitabName || !darsArray || !darsArray.length) return false;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxSheet = ss.getSheetByName(SHEET_DARS_INDEX);
  const nowIso = new Date().toISOString();

  const idxRows = [];

  for (let i = 0; i < darsArray.length; i++) {
    const item = darsArray[i];
    const darsId = genId_() + '_' + i;
    const sheetName = 'D_' + darsId;

    idxRows.push([
      darsId,
      kitabName.toString().trim(),
      (item.bab || 'Materi').toString().trim(),
      (item.judul || 'Pertemuan ' + (i + 1)).toString().trim(),
      item.notionLink || '',
      sheetName,
      nowIso,
      parseInt(item.timerSec) || 15
    ]);

    const newSheet = ss.insertSheet(sheetName);
    newSheet.appendRow(['ID', 'Type', 'Question', 'Answer', 'OptionsJSON', 'EaseFactor', 'Interval', 'Repetitions', 'NextReview', 'LastResult', 'LastAttempt', 'CardLevel', 'Explanation']);

    if (item.cards && item.cards.length) {
      const cardRows = item.cards.map(function(c, cIdx) {
        return [
          c.id || (genId_() + '_' + cIdx),
          c.type || 'flashcard',
          c.question || '',
          c.answer || '',
          c.options ? JSON.stringify(c.options) : '',
          2.5,
          0,
          0,
          nowIso,
          '',
          '',
          parseInt(c.cardLevel) || 1,
          c.explanation || ''
        ];
      });
      newSheet.getRange(2, 1, cardRows.length, cardRows[0].length).setValues(cardRows);
    }
  }

  if (idxRows.length > 0) {
    idxSheet.getRange(idxSheet.getLastRow() + 1, 1, idxRows.length, idxRows[0].length).setValues(idxRows);
  }

  SpreadsheetApp.flush();
  invalidateCache_();
  return true;
}

function deleteKitab(kitabName) {
  if (!kitabName) return false;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxSheet = ss.getSheetByName(SHEET_DARS_INDEX);
  if (!idxSheet || idxSheet.getLastRow() < 2) return true;

  const targetName = kitabName.toString().trim().toLowerCase();
  const data = idxSheet.getDataRange().getValues();
  const rowsToKeep = [data[0]];
  const sheetsToDelete = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowKitab = (row[1] || '').toString().trim().toLowerCase();
    if (rowKitab === targetName) {
      const sheetName = row[5];
      if (sheetName) sheetsToDelete.push(sheetName);
    } else {
      rowsToKeep.push(row);
    }
  }

  sheetsToDelete.forEach(function(sName) {
    try {
      const sh = ss.getSheetByName(sName);
      if (sh) ss.deleteSheet(sh);
    } catch (e) {}
  });

  idxSheet.clearContents();
  if (rowsToKeep.length > 0) {
    idxSheet.getRange(1, 1, rowsToKeep.length, rowsToKeep[0].length).setValues(rowsToKeep);
  }

  SpreadsheetApp.flush();
  invalidateCache_();
  return true;
}

function getSheetNameForDars_(darsId) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const data = ss.getSheetByName(SHEET_DARS_INDEX).getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === darsId.toString()) return data[i][5];
  }
  return null;
}

function ensureCardLevelColumn_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol >= 13) return;
  if (lastCol < 12) {
    sheet.getRange(1, 12).setValue('CardLevel');
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const range = sheet.getRange(2, 12, lastRow - 1, 1);
      const values = range.getValues();
      let updated = false;
      for (let i = 0; i < values.length; i++) {
        if (!values[i][0]) {
          values[i][0] = 1;
          updated = true;
        }
      }
      if (updated) range.setValues(values);
    }
  }
  if (sheet.getLastColumn() < 13) {
    sheet.getRange(1, 13).setValue('Explanation');
  }
}

// ==============================================
// DATA UNTUK APLIKASI
// ==============================================

function getInitialData() {
  const cached = getCachedInitialPayload_();
  if (cached) {
    cached.appUrl = ScriptApp.getService().getUrl();
    return cached;
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!ss.getSheetByName(SHEET_DARS_INDEX)) {
    initDB();
  }

  const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (settingsSheet) {
    if (settingsSheet.getLastColumn() < 3) settingsSheet.getRange(1, 3).setValue('GeminiApiKey');
    if (settingsSheet.getLastColumn() < 4) settingsSheet.getRange(1, 4).setValue('WelcomeText');
  }
  const settingsData = settingsSheet ? settingsSheet.getDataRange().getValues() : [];
  const settings = {
    targetName: settingsData[1] ? settingsData[1][0] : 'Target Ujian',
    targetDate: settingsData[1] ? settingsData[1][1] : new Date().toISOString(),
    hasApiKey: !!(settingsData[1] && settingsData[1][2] && settingsData[1][2].toString().trim().length > 5),
    welcomeText: settingsData[1] && settingsData[1][3] ? settingsData[1][3].toString() : ''
  };

  const idxData = ss.getSheetByName(SHEET_DARS_INDEX).getDataRange().getValues();
  const now = new Date();
  const darsList = [];
  const cardMeta = [];

  let grandTotalCards = 0;
  let grandTotalLevelScore = 0;
  let totalWeakCards = 0;
  const levelDistribution = [0, 0, 0, 0, 0, 0];
  const kitabStats = {};

  for (let i = 1; i < idxData.length; i++) {
    if (!idxData[i][0]) continue;
    const darsId = idxData[i][0].toString();
    const kName = (idxData[i][1] || 'Tanpa Kitab').toString();
    const sheetName = idxData[i][5];
    const sheet = ss.getSheetByName(sheetName);
    let total = 0, due = 0, mastered = 0;

    if (!kitabStats[kName]) {
      kitabStats[kName] = { name: kName, levels: [0, 0, 0, 0, 0, 0], total: 0 };
    }

    if (sheet && sheet.getLastRow() > 1) {
      ensureCardLevelColumn_(sheet);
      const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 12).getValues();
      for (let r = 0; r < data.length; r++) {
        if (!data[r][0]) continue;
        cardMeta.push({ id: data[r][0].toString(), darsId: darsId, kitab: kName });
        total++;
        grandTotalCards++;
        const nextReview = data[r][8] ? new Date(data[r][8]) : now;
        const reps = parseInt(data[r][7]) || 0;
        const lvl = Math.max(1, Math.min(6, parseInt(data[r][11]) || 1));

        levelDistribution[lvl - 1]++;
        kitabStats[kName].levels[lvl - 1]++;
        kitabStats[kName].total++;

        grandTotalLevelScore += Math.max(0, Math.min(5, lvl - 1));
        if (lvl <= 2) totalWeakCards++;

        if (isCardDue_(data[r][8], now)) due++;
        if (reps >= 3) mastered++;
      }
    }

    darsList.push({
      id: darsId, kitab: idxData[i][1], bab: idxData[i][2], judul: idxData[i][3],
      notionLink: idxData[i][4], createdAt: idxData[i][6] ? idxData[i][6].toString() : '',
      timerSec: parseInt(idxData[i][7]) || 15,
      totalCards: total, dueCount: due, masteredCount: mastered
    });
  }

  const userTier = calculateUserTier_(grandTotalCards, grandTotalLevelScore);
  const stats = getProgressStats();
  stats.userTier = userTier;
  stats.totalWeakCards = totalWeakCards;
  stats.levelDistribution = levelDistribution;
  stats.kitabStats = kitabStats;

  const result = { settings: settings, darsList: darsList, stats: stats, cardMeta: cardMeta };

  setCachedInitialPayload_(result);

  result.appUrl = ScriptApp.getService().getUrl();
  return result;
}

function calculateUserTier_(totalCards, totalLevelScore) {
  if (!totalCards || totalCards === 0) {
    return { name: "Mubtadi' (مبتدئ)", pct: 0, nextTier: 'Mutawassith (متوسط)', badgeColor: 'bg-gray-200 text-black', points: 0, maxPoints: 0 };
  }
  const maxPossible = totalCards * 5;
  const pct = Math.round((totalLevelScore / maxPossible) * 100);

  if (pct >= 85) {
    return { name: 'Mutqin (متقن)', pct: pct, nextTier: 'Tingkat Maksimal!', badgeColor: 'bg-neo-purple text-white', points: totalLevelScore, maxPoints: maxPossible };
  } else if (pct >= 60) {
    return { name: 'Muntahi (منتهي)', pct: pct, nextTier: 'Mutqin (متقن)', badgeColor: 'bg-neo-green text-black', points: totalLevelScore, maxPoints: maxPossible };
  } else if (pct >= 30) {
    return { name: 'Mutawassith (متوسط)', pct: pct, nextTier: 'Muntahi (منتهي)', badgeColor: 'bg-neo-blue text-black', points: totalLevelScore, maxPoints: maxPossible };
  } else {
    return { name: "Mubtadi' (مبتدئ)", pct: pct, nextTier: 'Mutawassith (متوسط)', badgeColor: 'bg-neo-yellow text-black', points: totalLevelScore, maxPoints: maxPossible };
  }
}

function searchAllCards(query) {
  if (!query || query.toString().trim().length < 2) return [];
  const q = query.toString().trim().toLowerCase();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxSheet = ss.getSheetByName(SHEET_DARS_INDEX);
  if (!idxSheet || idxSheet.getLastRow() < 2) return [];

  const idxData = idxSheet.getDataRange().getValues();
  const results = [];

  for (let i = 1; i < idxData.length; i++) {
    const row = idxData[i];
    if (!row[0]) continue;
    const darsId = row[0].toString();
    const kitab = (row[1] || '').toString();
    const bab = (row[2] || '').toString();
    const judul = (row[3] || '').toString();
    const sheetName = row[5];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) continue;

    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (!data[r][0]) continue;
      const question = (data[r][2] || '').toString();
      const answer = (data[r][3] || '').toString();
      const optionsStr = (data[r][4] || '').toString();

      if (question.toLowerCase().indexOf(q) !== -1 ||
          answer.toLowerCase().indexOf(q) !== -1 ||
          optionsStr.toLowerCase().indexOf(q) !== -1) {
        results.push({
          cardId: data[r][0].toString(),
          darsId: darsId,
          kitab: kitab,
          bab: bab,
          judul: judul,
          type: data[r][1] || 'flashcard',
          question: question,
          answer: answer,
          cardLevel: parseInt(data[r][11]) || 1
        });
      }
    }
  }

  return results.slice(0, 50);
}

function getDarsCards(darsId) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = getSheetNameForDars_(darsId);
  if (!sheetName) return [];
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];

  ensureCardLevelColumn_(sheet);

  const data = sheet.getDataRange().getValues();
  const now = new Date();
  const cards = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    const nextReview = data[i][8] ? new Date(data[i][8]) : now;
    cards.push({
      id: data[i][0].toString(), type: data[i][1], question: data[i][2], answer: data[i][3],
      options: data[i][4] ? JSON.parse(data[i][4]) : null,
      easeFactor: parseFloat(data[i][5]) || 2.5, interval: parseInt(data[i][6]) || 0,
      repetitions: parseInt(data[i][7]) || 0, nextReview: nextReview.toISOString(),
      isDue: isCardDue_(data[i][8], now), lastResult: data[i][9] || '',
      lastAttempt: data[i][10] ? data[i][10].toString() : '',
      cardLevel: parseInt(data[i][11]) || 1,
      explanation: data[i][12] ? data[i][12].toString() : ''
    });
  }
  return cards;
}

// ==============================================
// CRUD SOAL (per dars)
// ==============================================

function saveNewCard(darsId, cardObj) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = getSheetNameForDars_(darsId);
  const sheet = ss.getSheetByName(sheetName);
  ensureCardLevelColumn_(sheet);
  sheet.appendRow([
    cardObj.id || genId_(), cardObj.type, cardObj.question, cardObj.answer,
    cardObj.options ? JSON.stringify(cardObj.options) : '', 2.5, 0, 0, new Date().toISOString(), '', '', cardObj.cardLevel ? parseInt(cardObj.cardLevel) : 1
  ]);
  invalidateCache_();
  return true;
}

function updateCard(darsId, cardObj) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = getSheetNameForDars_(darsId);
  const sheet = ss.getSheetByName(sheetName);
  ensureCardLevelColumn_(sheet);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === cardObj.id.toString()) {
      sheet.getRange(i + 1, 2, 1, 4).setValues([[cardObj.type, cardObj.question, cardObj.answer, cardObj.options ? JSON.stringify(cardObj.options) : '']]);
      if (cardObj.cardLevel !== undefined) {
        sheet.getRange(i + 1, 12).setValue(parseInt(cardObj.cardLevel) || 1);
      }
      invalidateCache_();
      return true;
    }
  }
  return false;
}

function deleteCard(darsId, cardId) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = getSheetNameForDars_(darsId);
  const sheet = ss.getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === cardId.toString()) {
      sheet.deleteRow(i + 1);
      invalidateCache_();
      return true;
    }
  }
  return false;
}

function saveBulkCards(darsId, cardsArray) {
  if (!cardsArray || cardsArray.length === 0) return false;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = getSheetNameForDars_(darsId);
  const sheet = ss.getSheetByName(sheetName);
  ensureCardLevelColumn_(sheet);

  const rows = cardsArray.map(function (c) {
    return [c.id || genId_(), c.type, c.question, c.answer, c.options ? JSON.stringify(c.options) : '', 2.5, 0, 0, new Date().toISOString(), '', '', c.cardLevel ? parseInt(c.cardLevel) : 1];
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  invalidateCache_();
  return true;
}

function moveCard(fromDarsId, toDarsId, cardId) {
  if (!fromDarsId || !toDarsId || !cardId || fromDarsId === toDarsId) return false;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const fromSheetName = getSheetNameForDars_(fromDarsId);
  const toSheetName = getSheetNameForDars_(toDarsId);
  if (!fromSheetName || !toSheetName) return false;

  const fromSheet = ss.getSheetByName(fromSheetName);
  const toSheet = ss.getSheetByName(toSheetName);
  if (!fromSheet || !toSheet) return false;

  ensureCardLevelColumn_(fromSheet);
  ensureCardLevelColumn_(toSheet);

  const data = fromSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === cardId.toString()) {
      const rowData = data[i];
      toSheet.appendRow(rowData);
      fromSheet.deleteRow(i + 1);
      invalidateCache_();
      return true;
    }
  }
  return false;
}

// ==============================================
// SPACED REPETITION (SISTEM LEITNER & MAKE IT STICK)
// ==============================================

function computeSM2_(ef, interval, reps, quality, currentLevel, targetDateIso) {
  currentLevel = parseInt(currentLevel) || 1;
  quality = parseInt(quality) || 0;

  // Jadwal 6 Kotak Leitner (hari):
  // 1: 1 hari, 2: 3 hari, 3: 7 hari, 4: 14 hari, 5: 21 hari, 6: 30 hari
  const LEITNER_DAYS = [1, 3, 7, 14, 21, 30];

  let nextLevel = 1;
  if (quality >= 5) {
    // Benar / Ingat: Naik ke kotak berikutnya
    nextLevel = Math.min(6, currentLevel + 1);
  } else if (quality === 3) {
    // Ragu: Level tetap (hindari illusion of competence)
    nextLevel = currentLevel;
  } else {
    // Lupa / Salah: Reset keras ke Kotak 1
    nextLevel = 1;
  }

  let nextInterval = LEITNER_DAYS[nextLevel - 1] || 1;

  // Ragu: percepat jadwal ulang (50% dari interval normal)
  if (quality === 3) {
    nextInterval = Math.max(1, Math.floor(nextInterval * 0.5));
  }

  // Teori Cepeda (2008): Batasi interval jika mendekati target ujian
  if (targetDateIso) {
    try {
      const targetTime = new Date(targetDateIso).getTime();
      const diffDays = Math.floor((targetTime - Date.now()) / 86400000);
      if (diffDays > 0 && nextInterval > diffDays) {
        nextInterval = Math.max(1, Math.floor(diffDays / 2));
      }
    } catch (e) {}
  }

  const nextReview = new Date();
  nextReview.setDate(nextReview.getDate() + nextInterval);

  return {
    ef: 2.5,
    interval: nextInterval,
    reps: nextLevel,
    nextReview: nextReview.toISOString(),
    cardLevel: nextLevel
  };
}

/**
 * quality: 2 = Salah/Lupa, 3 = Ragu, 5 = Benar/Ingat
 * mode: 'per_dars' | 'interleave' | 'latihan_bebas'
 */
function recordAttempt(darsId, cardId, quality, mode) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = getSheetNameForDars_(darsId);
  const sheet = ss.getSheetByName(sheetName);
  ensureCardLevelColumn_(sheet);
  const data = sheet.getDataRange().getValues();

  let targetDateIso = '';
  try {
    const setSheet = ss.getSheetByName(SHEET_SETTINGS);
    if (setSheet && setSheet.getLastRow() >= 2) {
      const tdVal = setSheet.getRange(2, 2).getValue();
      if (tdVal) targetDateIso = new Date(tdVal).toISOString();
    }
  } catch (e) {}

  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === cardId.toString()) {
      const ef = parseFloat(data[i][5]) || 2.5;
      const interval = parseInt(data[i][6]) || 0;
      const reps = parseInt(data[i][7]) || 0;
      const currentLevel = parseInt(data[i][11]) || 1;

      const result = computeSM2_(ef, interval, reps, quality, currentLevel, targetDateIso);
      const nowIso = new Date().toISOString();

      sheet.getRange(i + 1, 6, 1, 7).setValues([[
        result.ef, result.interval, result.reps, result.nextReview,
        quality >= 3 ? 'Benar' : 'Salah', nowIso, result.cardLevel
      ]]);

      const logSheet = ss.getSheetByName(SHEET_LOG);
      logSheet.appendRow([nowIso, darsId, cardId, data[i][1], quality, quality >= 3, mode || 'per_dars']);

      SpreadsheetApp.flush();
      invalidateCache_();
      return { interval: result.interval, nextReview: result.nextReview, repetitions: result.reps, cardLevel: result.cardLevel };
    }
  }
  return null;
}

function getQuizQueue(darsIds, mode, dueOnly) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxData = ss.getSheetByName(SHEET_DARS_INDEX).getDataRange().getValues();
  const now = new Date();
  let queue = [];
  const targetIds = (darsIds && darsIds.length) ? darsIds.map(function(id) { return (id || '').toString().trim(); }) : null;

  for (let i = 1; i < idxData.length; i++) {
    const darsId = idxData[i][0].toString().trim();
    if (targetIds && targetIds.length && targetIds.indexOf(darsId) === -1) continue;
    const sheetName = idxData[i][5];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) continue;

    ensureCardLevelColumn_(sheet);

    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (!data[r][0]) continue;
      if (dueOnly && !isCardDue_(data[r][8], now)) continue;
      queue.push({
        id: data[r][0].toString(), darsId: darsId, darsLabel: idxData[i][1] + ' - ' + idxData[i][3],
        type: data[r][1], question: data[r][2], answer: data[r][3],
        options: data[r][4] ? JSON.parse(data[r][4]) : null,
        cardLevel: parseInt(data[r][11]) || 1,
        explanation: data[r][12] ? data[r][12].toString() : ''
      });
    }
  }

  if (mode === 'interleave' || dueOnly) {
    for (let i = queue.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      const t = queue[i]; queue[i] = queue[j]; queue[j] = t;
    }
  }
  return queue;
}

function getWeakCardsQueue() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxData = ss.getSheetByName(SHEET_DARS_INDEX).getDataRange().getValues();
  let queue = [];

  for (let i = 1; i < idxData.length; i++) {
    const darsId = idxData[i][0].toString();
    const sheetName = idxData[i][5];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) continue;

    ensureCardLevelColumn_(sheet);
    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (!data[r][0]) continue;
      const lvl = parseInt(data[r][11]) || 1;
      if (lvl <= 2) {
        queue.push({
          id: data[r][0].toString(), darsId: darsId, darsLabel: idxData[i][1] + ' - ' + idxData[i][3],
          type: data[r][1], question: data[r][2], answer: data[r][3],
          options: data[r][4] ? JSON.parse(data[r][4]) : null,
          cardLevel: lvl,
          explanation: data[r][12] ? data[r][12].toString() : ''
        });
      }
    }
  }

  for (let i = queue.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const t = queue[i]; queue[i] = queue[j]; queue[j] = t;
  }
  return queue;
}

function getCardsByLevelQueue(levels, kitabName, darsId) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idxData = ss.getSheetByName(SHEET_DARS_INDEX).getDataRange().getValues();
  let queue = [];
  const targetLevels = (levels && levels.length) ? levels.map(function(l) { return parseInt(l); }) : [1];
  const filterKitab = (kitabName && kitabName !== 'all') ? kitabName.toString().trim().toLowerCase() : null;
  const filterDarsId = (darsId && darsId !== 'all') ? darsId.toString().trim() : null;

  for (let i = 1; i < idxData.length; i++) {
    if (!idxData[i][0]) continue;
    const currentDarsId = idxData[i][0].toString().trim();
    if (filterDarsId && currentDarsId !== filterDarsId) continue;

    const kName = (idxData[i][1] || '').toString().trim();
    if (filterKitab && kName.toLowerCase() !== filterKitab) continue;

    const sheetName = idxData[i][5];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) continue;

    ensureCardLevelColumn_(sheet);
    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (!data[r][0]) continue;
      const lvl = parseInt(data[r][11]) || 1;
      if (targetLevels.indexOf(lvl) !== -1) {
        queue.push({
          id: data[r][0].toString(),
          darsId: currentDarsId,
          darsLabel: idxData[i][1] + ' - ' + idxData[i][3],
          type: data[r][1],
          question: data[r][2],
          answer: data[r][3],
          options: data[r][4] ? JSON.parse(data[r][4]) : null,
          cardLevel: lvl,
          explanation: data[r][12] ? data[r][12].toString() : ''
        });
      }
    }
  }

  for (let i = queue.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const t = queue[i]; queue[i] = queue[j]; queue[j] = t;
  }
  return queue;
}

// ==============================================
// PROGRESS / STATISTIK
// ==============================================

function getProgressStats() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const logSheet = ss.getSheetByName(SHEET_LOG);
  if (!logSheet || logSheet.getLastRow() < 2) return { accuracy7d: null, totalAttempts7d: 0, streakDays: 0, bestStreakDays: 0, bestAnswerStreak: 0, todayAttempts: 0, history: [] };

  const data = logSheet.getDataRange().getValues();
  const now = new Date();
  const todayKey = now.toISOString().slice(0, 10);
  const sevenDaysAgo = new Date(now.getTime() - 7 * 86400000);
  let total7 = 0, correct7 = 0;
  const daysWithAttempt = {};
  let todayCount = 0;
  const history = [];
  let currentAnswerStreak = 0;
  let maxAnswerStreak = 0;

  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    const isCorrect = (data[i][5] === true || data[i][5] === 'TRUE');
    if (isCorrect) {
      currentAnswerStreak++;
      if (currentAnswerStreak > maxAnswerStreak) maxAnswerStreak = currentAnswerStreak;
    } else {
      currentAnswerStreak = 0;
    }
  }

  for (let i = data.length - 1; i >= 1; i--) {
    if (!data[i][0]) continue;
    const ts = new Date(data[i][0]);
    const dayKey = ts.toISOString().slice(0, 10);
    daysWithAttempt[dayKey] = (daysWithAttempt[dayKey] || 0) + 1;

    if (dayKey === todayKey) {
      todayCount++;
    }
    
    if (ts >= sevenDaysAgo) {
      total7++;
      if (data[i][5] === true || data[i][5] === 'TRUE') correct7++;
    }

    if (history.length < 20) {
      history.push({
        timestamp: ts.toISOString(),
        darsId: data[i][1] || '',
        cardId: data[i][2] || '',
        type: data[i][3] || '',
        quality: parseInt(data[i][4]) || 0,
        correct: data[i][5] === true || data[i][5] === 'TRUE',
        mode: data[i][6] || ''
      });
    }
  }

  let streak = 0;
  let cursor = new Date();
  while (true) {
    const key = cursor.toISOString().slice(0, 10);
    if (daysWithAttempt[key]) { streak++; cursor.setDate(cursor.getDate() - 1); } else break;
  }

  const sortedDays = Object.keys(daysWithAttempt).sort();
  let maxStreakDays = 0;
  let tempStreak = 0;
  let prevDate = null;

  for (let i = 0; i < sortedDays.length; i++) {
    const curDate = new Date(sortedDays[i]);
    if (prevDate) {
      const diffMs = curDate.getTime() - prevDate.getTime();
      const diffDays = Math.round(diffMs / 86400000);
      if (diffDays === 1) {
        tempStreak++;
      } else if (diffDays > 1) {
        tempStreak = 1;
      }
    } else {
      tempStreak = 1;
    }
    if (tempStreak > maxStreakDays) maxStreakDays = tempStreak;
    prevDate = curDate;
  }
  if (streak > maxStreakDays) maxStreakDays = streak;

  return {
    accuracy7d: total7 ? Math.round((correct7 / total7) * 100) : null,
    totalAttempts7d: total7,
    todayAttempts: todayCount,
    streakDays: streak,
    bestStreakDays: maxStreakDays,
    bestAnswerStreak: maxAnswerStreak,
    dailyAttempts: daysWithAttempt,
    history: history
  };
}

// ==============================================
// SETTINGS
// ==============================================

function saveSettings(name, dateStr, geminiApiKey, welcomeText) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  if (sheet.getLastColumn() < 3) sheet.getRange(1, 3).setValue('GeminiApiKey');
  if (sheet.getLastColumn() < 4) sheet.getRange(1, 4).setValue('WelcomeText');
  
  sheet.getRange(2, 1, 1, 2).setValues([[name, dateStr]]);
  if (geminiApiKey !== undefined && geminiApiKey !== null && geminiApiKey.toString().trim().length > 0) {
    sheet.getRange(2, 3).setValue(geminiApiKey.toString().trim());
  }
  if (welcomeText !== undefined && welcomeText !== null) {
    sheet.getRange(2, 4).setValue(welcomeText.toString().trim());
  }
  
  const cached = getCachedInitialPayload_();
  if (cached && cached.settings) {
    cached.settings.targetName = name;
    cached.settings.targetDate = dateStr;
    if (geminiApiKey !== undefined && geminiApiKey !== null && geminiApiKey.toString().trim().length > 0) {
      cached.settings.hasApiKey = true;
    }
    if (welcomeText !== undefined && welcomeText !== null) {
      cached.settings.welcomeText = welcomeText.toString().trim();
    }
    setCachedInitialPayload_(cached);
  } else {
    invalidateCache_();
  }
  return true;
}

function getStoredApiKey_() {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_SETTINGS);
  if (!sheet || sheet.getLastColumn() < 3) return '';
  const val = sheet.getRange(2, 3).getValue();
  return val ? val.toString().trim() : '';
}

function askAiChat(history, cardContext) {
  const apiKey = getStoredApiKey_();
  if (!apiKey) {
    throw new Error('API Key Gemini belum disetel. Buka menu Pengaturan (ikon gir) lalu masukkan API Key Gemini Anda.');
  }

  cardContext = cardContext || {};
  const systemPrompt = 'Kamu adalah asisten ustadz / guru ilmu turats Islam dan fiqih yang alim, santun, ringkas, dan mendidik.\n' +
    'Konteks Pertanyaan Kuis Saat Ini:\n' +
    '- Materi / Kitab: ' + (cardContext.darsLabel || '-') + '\n' +
    '- Pertanyaan: ' + (cardContext.question || '-') + '\n' +
    '- Kunci Jawaban Benar: ' + (cardContext.correctAnswer || '-') + '\n\n' +
    'Aturan Menjawab:\n' +
    '1. Berikan penjelasan ringkas dan padat mengapa jawaban tersebut benar.\n' +
    '2. Sertakan ibarat kitab / kaidah syar\'i ringkas jika relevan.\n' +
    '3. Jawab pertanyaan santri dengan bahasa Indonesia yang santun dan mudah dipahami.';

  const contents = [];
  if (history && history.length) {
    for (let i = 0; i < history.length; i++) {
      contents.push({
        role: history[i].role === 'user' ? 'user' : 'model',
        parts: [{ text: history[i].text }]
      });
    }
  }

  const payload = {
    system_instruction: {
      parts: [{ text: systemPrompt }]
    },
    contents: contents
  };

  const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=' + apiKey;
  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  const code = response.getResponseCode();
  const text = response.getContentText();

  if (code !== 200) {
    throw new Error('Gagal menghubungi Gemini AI (' + code + '): ' + text);
  }

  const json = JSON.parse(text);
  if (json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts[0]) {
    return json.candidates[0].content.parts[0].text;
  }
  throw new Error('Format balasan Gemini tidak dikenali.');
}

function saveCardExplanation(darsId, cardId, explanation) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = getSheetNameForDars_(darsId);
  const sheet = ss.getSheetByName(sheetName);
  ensureCardLevelColumn_(sheet);

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === cardId.toString()) {
      sheet.getRange(i + 1, 13).setValue(explanation || '');
      invalidateCache_();
      return true;
    }
  }
  return false;
}

// ==============================================
// SPEED RUN LEADERBOARD
// ==============================================

function saveSpeedRunScore(scoreObj) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_SPEEDRUN);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SPEEDRUN);
    sheet.getRange(1, 1, 1, 6).setValues([["Timestamp", "Kitab", "DurationSec", "Score", "TotalAnswered", "SpeedPcm"]]);
  }
  const nowIso = new Date().toISOString();
  sheet.appendRow([
    nowIso,
    scoreObj.kitab || 'Semua Kitab',
    parseInt(scoreObj.durationSec) || 60,
    parseInt(scoreObj.score) || 0,
    parseInt(scoreObj.totalAnswered) || 0,
    parseInt(scoreObj.speedPcm) || 0
  ]);
  return true;
}

function getSpeedRunLeaderboard() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_SPEEDRUN);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    list.push({
      timestamp: data[i][0] ? data[i][0].toString() : '',
      kitab: data[i][1] || 'Semua Kitab',
      durationSec: parseInt(data[i][2]) || 60,
      score: parseInt(data[i][3]) || 0,
      totalAnswered: parseInt(data[i][4]) || 0,
      speedPcm: parseInt(data[i][5]) || 0
    });
  }

  list.sort(function(a, b) {
    if (b.score !== a.score) return b.score - a.score;
    return b.speedPcm - a.speedPcm;
  });

  return list.slice(0, 10);
}

function resetSpeedRunScores() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_SPEEDRUN);
  if (!sheet) return true;
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }
  return true;
}