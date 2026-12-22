/**
 * 115四上期末複習｜聖誕樹彩繪與裝飾派對 - GAS 後端
 * 1. 自動建立「班級總覽」與「逐題明細」兩個工作表分頁
 * 2. 自動將每位學生的作品 PNG 存入 Google 雲端硬碟資料夾（依座號姓名命名，同名自動更新）
 */

// 若要指定特定雲端硬碟資料夾，請貼上資料夾網址最後的 ID；留空則自動存於「試算表同層資料夾 / 學生聖誕樹作品集」
var TARGET_FOLDER_ID = '';
var ARTWORK_SUBFOLDER_NAME = '學生聖誕樹作品集';

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('115四上期末複習｜聖誕樹彩繪與裝飾派對')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function doPost(e) {
  try {
    var raw = e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);
    var res;
    if (payload.action === 'saveArtwork') {
      res = saveStudentArtwork(payload);
    } else if (payload.action === 'loadProgress') {
      res = loadStudentProgress(payload.student);
    } else {
      res = saveQuizTelemetry(payload);
    }
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrCreateSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e2e8f0');
  }
  return sheet;
}

function getArtworkFolder_(ss) {
  var parentFolder = null;
  if (TARGET_FOLDER_ID) {
    parentFolder = DriveApp.getFolderById(TARGET_FOLDER_ID);
  } else {
    var parents = DriveApp.getFileById(ss.getId()).getParents();
    parentFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  }
  var subFolders = parentFolder.getFoldersByName(ARTWORK_SUBFOLDER_NAME);
  if (subFolders.hasNext()) {
    return subFolders.next();
  }
  return parentFolder.createFolder(ARTWORK_SUBFOLDER_NAME);
}

/**
 * 接收前端傳來的作答情況，寫入 Google 試算表
 */
function saveQuizTelemetry(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('找不到綁定的試算表！請從 Google 試算表的「擴充功能 → Apps Script」開啟專案。');
    }
    var now = new Date();
    var student = payload.student || '未選擇座號';

    var summaryHeaders = [
      '最後更新時間', '座號姓名', '已完成題數', '一次答對率(%)',
      '總點擊正確率(%)', '亂猜程度(%)', '亂猜等級',
      '秒猜題數(<2.5秒)', '連錯題數(>=3次)',
      '平均每題停留(秒)', '總作答時間(秒)', '各題停留與作答明細', '作品雲端連結'
    ];
    var summarySheet = getOrCreateSheet_(ss, '班級總覽', summaryHeaders);

    var data = summarySheet.getDataRange().getValues();
    var targetRow = -1;
    var existingUrl = '';
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] === student) {
        targetRow = i + 1;
        existingUrl = data[i][12] || '';
        break;
      }
    }

    var rowData = [
      now,
      student,
      payload.solvedCount + ' / ' + payload.totalQuestions,
      payload.firstTryAccuracy,
      payload.clickAccuracy,
      payload.guessScore,
      payload.guessLevel,
      payload.fastGuessCount,
      payload.multiWrongCount,
      payload.avgTimeSec,
      payload.totalTimeSec,
      payload.detailSummary || '',
      existingUrl
    ];

    if (targetRow > 0) {
      summarySheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    } else {
      summarySheet.appendRow(rowData);
    }

    if (payload.latestQuestion) {
      var detailHeaders = [
        '時間戳記', '座號姓名', '題號', '科目與單元',
        '該題停留時間(秒)', '嘗試次數', '是否一次答對', '是否疑似秒猜'
      ];
      var detailSheet = getOrCreateSheet_(ss, '逐題明細', detailHeaders);
      var lq = payload.latestQuestion;
      detailSheet.appendRow([
        now,
        student,
        'Q' + (lq.id + 1),
        lq.subject + '｜' + lq.unit,
        lq.timeSec,
        lq.attempts,
        lq.firstTryCorrect ? '是' : '否',
        lq.isFastGuess ? '是' : '否'
      ]);
    }

    // 3. 進度存檔（供學生下次從雲端載回作答進度與裝飾品位置）
    if (payload.stateJson) {
      var saveHeaders = ['最後更新時間', '座號姓名', '進度JSON'];
      var saveSheet = getOrCreateSheet_(ss, '進度存檔', saveHeaders);
      var saveData = saveSheet.getDataRange().getValues();
      var saveRow = -1;
      for (var j = 1; j < saveData.length; j++) {
        if (saveData[j][1] === student) {
          saveRow = j + 1;
          break;
        }
      }
      var saveRowData = [now, student, payload.stateJson];
      if (saveRow > 0) {
        saveSheet.getRange(saveRow, 1, 1, saveRowData.length).setValues([saveRowData]);
      } else {
        saveSheet.appendRow(saveRowData);
      }
    }

    return { success: true, updatedAt: now.toISOString() };
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 依座號姓名從雲端載回上次進度（優先讀「進度存檔」，若無則自動從「逐題明細」重建舊紀錄）
 */
function loadStudentProgress(student) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('找不到綁定的試算表');
    }
    var targetStu = (student || '').toString().trim();
    if (!targetStu) {
      return { success: true, found: false };
    }

    // 1. 優先讀取「進度存檔」（完整含裝飾位置與祝福語）
    var saveSheet = ss.getSheetByName('進度存檔');
    if (saveSheet) {
      var data = saveSheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if ((data[i][1] || '').toString().trim() === targetStu && data[i][2]) {
          return {
            success: true,
            found: true,
            source: '進度存檔',
            updatedAt: data[i][0] ? data[i][0].toString() : '',
            state: JSON.parse(data[i][2])
          };
        }
      }
    }

    // 2. 備援：若學生在「進度存檔」上線前已作答，自動從「逐題明細」救援重建
    var detailSheet = ss.getSheetByName('逐題明細');
    if (detailSheet) {
      var dData = detailSheet.getDataRange().getValues();
      var solvedMap = {};
      var qMetrics = [];
      for (var r = 1; r < dData.length; r++) {
        if ((dData[r][1] || '').toString().trim() === targetStu) {
          var qLabel = (dData[r][2] || '').toString().trim(); // 例如 "Q1"
          var qNum = parseInt(qLabel.replace(/[^0-9]/g, ''), 10);
          if (!isNaN(qNum) && qNum >= 1 && qNum <= 18) {
            var qId = qNum - 1;
            solvedMap[qId] = {
              id: qId,
              attempts: Number(dData[r][5]) || 1,
              firstTryCorrect: dData[r][6] === '是',
              totalMs: Math.round((Number(dData[r][4]) || 0) * 1000),
              firstClickMs: null,
              isFastGuess: dData[r][7] === '是',
              solved: true
            };
          }
        }
      }
      var solvedIds = Object.keys(solvedMap).map(function(k) { return Number(k); });
      if (solvedIds.length > 0) {
        solvedIds.forEach(function(id) { qMetrics.push(solvedMap[id]); });
        return {
          success: true,
          found: true,
          source: '逐題明細重建',
          state: {
            solvedIds: solvedIds,
            qMetrics: qMetrics,
            placedStickers: [],
            wishText: ''
          }
        };
      }
    }

    return { success: true, found: false };
  } catch (err) {
    return { success: false, found: false, error: err.toString() };
  }
}

/**
 * 接收前端傳來的學生完成圖 PNG (Base64)，存入老師的 Google 雲端硬碟資料夾
 */
function saveStudentArtwork(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('找不到綁定的試算表！請從 Google 試算表的「擴充功能 → Apps Script」開啟專案。');
    }

    var student = payload.student || '未選擇座號';
    var fileName = payload.fileName || (student.replace(/\s+/g, '_') + '_聖誕樹作品.png');
    var base64Data = (payload.imageBase64 || '').replace(/^data:image\/\w+;base64,/, '');
    if (!base64Data) {
      throw new Error('圖片資料為空');
    }

    var folder = getArtworkFolder_(ss);
    // 移除同名舊檔，確保資料夾內每位學生只保留最新作品
    var existingFiles = folder.getFilesByName(fileName);
    while (existingFiles.hasNext()) {
      existingFiles.next().setTrashed(true);
    }

    var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/png', fileName);
    var file = folder.createFile(blob);
    var fileUrl = file.getUrl();

    // 同步將作品連結更新至「班級總覽」第 13 欄
    var summarySheet = ss.getSheetByName('班級總覽');
    if (summarySheet) {
      var data = summarySheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (data[i][1] === student) {
          summarySheet.getRange(i + 1, 13).setValue(fileUrl);
          break;
        }
      }
    }

    return {
      success: true,
      fileName: fileName,
      fileUrl: fileUrl,
      folderName: folder.getName()
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 專門用來觸發 Google 雲端硬碟權限授權（無 try/catch，執行時會跳出授權視窗）
 */
function authorizeDrive() {
  var tempFile = DriveApp.createFile('__gas_auth_check.txt', 'ok');
  tempFile.setTrashed(true);
  Logger.log('Drive 完整讀寫授權成功！');
}

/**
 * 測試函式：在 Apps Script 編輯器按「執行」即可同時測試試算表寫入與雲端硬碟存圖權限
 */
function testWrite() {
  var res = saveQuizTelemetry({
    student: '00號 測試學生',
    solvedCount: 1,
    totalQuestions: 18,
    firstTryAccuracy: 100,
    clickAccuracy: 100,
    guessScore: 0,
    guessLevel: '🟢 認真作答',
    fastGuessCount: 0,
    multiWrongCount: 0,
    avgTimeSec: 5.2,
    totalTimeSec: 5.2,
    detailSummary: 'Q1:5.2s(1次)',
    latestQuestion: {
      id: 0,
      subject: '國語',
      unit: '測試',
      timeSec: 5.2,
      attempts: 1,
      firstTryCorrect: true,
      isFastGuess: false
    }
  });
  // 測試存一張 1x1 透明 PNG 驗證 DriveApp 權限
  var tinyPng = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';
  var artRes = saveStudentArtwork({
    student: '00號 測試學生',
    fileName: '00號_測試學生_權限測試圖.png',
    imageBase64: tinyPng
  });
  Logger.log('Telemetry: ' + JSON.stringify(res));
  Logger.log('Artwork: ' + JSON.stringify(artRes));
}
