function doGet() {
  var template = HtmlService.createTemplateFromFile('Index');
  template.appUrl = ScriptApp.getService().getUrl();
  return template.evaluate()
    .setTitle('台北市舊衣')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getMapsApiKey() {
  return PropertiesService.getScriptProperties().getProperty('GOOGLE_MAPS_API_KEY') || '';
}

function getAppData() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var settingSheet = ss.getSheetByName("設定");
    var updateDate = "", lastUpdateDate = "", totalCountFromSetting = "";
    if (settingSheet) {
      updateDate = String(settingSheet.getRange("B1").getValue() || '').trim();
      lastUpdateDate = String(settingSheet.getRange("B2").getValue() || '').trim();
      totalCountFromSetting = String(settingSheet.getRange("B3").getValue() || '').trim();
    }

    var sheet = ss.getSheetByName("新資料") || ss.getSheets()[0];
    var lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return { records: [], info: { updateDate: '2026/11', lastUpdateDate: '2026/11', totalCount: 0 } };
    }

    var rows = sheet.getRange(1, 1, lastRow, Math.max(14, sheet.getLastColumn())).getValues();
    var records = [];

    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r[0]) continue;

      records.push({
        id: String(r[0] || '').trim(),
        district: String(r[1] || '').trim(),
        village: String(r[2] || '').trim(),
        address: String(r[3] || '').trim(),
        org: String(r[4] || '').trim(),
        phone: String(r[5] || '').trim(),
        mapUrl: String(r[9] || '').trim(),
        leader: String(r[10] || '').trim(),
        approvedQty: String(r[11] || '').trim(),
        totalQty: String(r[12] || '').trim()
      });
    }

    return {
      records: records,
      info: {
        updateDate: updateDate || '2026/11',
        lastUpdateDate: lastUpdateDate || '2026/11',
        totalCount: totalCountFromSetting || records.length
      }
    };
  } catch (err) {
    return {
      records: [],
      info: { updateDate: '錯誤', lastUpdateDate: '錯誤', totalCount: 0 },
      error: err.message
    };
  }
}

function runThreeStepProcess() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = ss.getSheetByName("新資料");
  const refSheet = ss.getSheetByName("地址整理");
  const assocSheet = ss.getSheetByName("協會");

  if (!targetSheet || !refSheet || !assocSheet) {
    throw new Error("找不到工作表，請確認名稱。");
  }

  targetSheet.getRange("J:M").clearContent().clearFormat();
  targetSheet.getRange("J1:M1").setValues([["新地址", "負責人", "申請數量", "申請總數"]]);
  SpreadsheetApp.flush();

  step0_matchAssociation(targetSheet, assocSheet);
  SpreadsheetApp.flush();
  Utilities.sleep(2000);

  step1_matchAddressCoord(targetSheet, refSheet);
  SpreadsheetApp.flush();
  Utilities.sleep(2000);

  step2_fillAndLinkJColumn(targetSheet);
  SpreadsheetApp.flush();
  Utilities.sleep(2000);

  compareNewAndOldData();
}

function step0_matchAssociation(targetSheet, assocSheet) {
  const assocLastRow = assocSheet.getLastRow();
  if (assocLastRow < 1) return;
  const assocValues = assocSheet.getRange(1, 2, assocLastRow, 6).getValues();
  const assocMap = new Map();
  for (let i = 0; i < assocValues.length; i++) {
    const key = String(assocValues[i][0]).trim();
    if (key !== "") {
      assocMap.set(key, {
        leader: String(assocValues[i][1]).trim(),
        applyCount: assocValues[i][3] === "" ? "" : assocValues[i][3],
        totalCount: assocValues[i][5] === "" ? "" : assocValues[i][5]
      });
    }
  }

  const targetLastRow = targetSheet.getLastRow();
  if (targetLastRow < 2) return;
  const numRows = targetLastRow - 1;
  const eValues = targetSheet.getRange(2, 5, numRows, 1).getValues();
  const klmRange = targetSheet.getRange(2, 11, numRows, 3);
  const klmValues = klmRange.getValues();

  for (let i = 0; i < numRows; i++) {
    const eText = String(eValues[i][0]).trim();
    if (eText !== "" && assocMap.has(eText)) {
      const info = assocMap.get(eText);
      klmValues[i][0] = info.leader;
      klmValues[i][1] = info.applyCount;
      klmValues[i][2] = info.totalCount;
    }
  }
  klmRange.setValues(klmValues);
}

function step1_matchAddressCoord(targetSheet, refSheet) {
  const refLastRow = refSheet.getLastRow();
  if (refLastRow < 2) return;
  // 依地址整理的 A 欄排序，並保持 A、B 欄為同一列配對。
  refSheet.getRange(2, 1, refLastRow - 1, 2).sort({ column: 1, ascending: true });
  const refValues = refSheet.getRange(2, 1, refLastRow - 1, 2).getValues();
  const coordMap = new Map();
  for (let i = 0; i < refValues.length; i++) {
    const key = String(refValues[i][0]).trim();
    const coord = String(refValues[i][1]).trim();
    if (key !== "" && coord !== "") coordMap.set(key, coord);
  }

  const targetLastRow = targetSheet.getLastRow();
  if (targetLastRow < 2) return;
  const numRows = targetLastRow - 1;
  const dValues = targetSheet.getRange(2, 4, numRows, 1).getValues();
  const jRange = targetSheet.getRange(2, 10, numRows, 1);
  const jValues = jRange.getValues();

  for (let i = 0; i < numRows; i++) {
    const dText = String(dValues[i][0]).trim();
    if (dText !== "" && coordMap.has(dText)) {
      jValues[i][0] = coordMap.get(dText);
    }
  }
  jRange.setValues(jValues);
}

function step2_fillAndLinkJColumn(targetSheet) {
  const targetLastRow = targetSheet.getLastRow();
  if (targetLastRow < 2) return;
  const numRows = targetLastRow - 1;
  const bValues = targetSheet.getRange(2, 2, numRows, 1).getValues();
  const dValues = targetSheet.getRange(2, 4, numRows, 1).getValues();
  const jRange = targetSheet.getRange(2, 10, numRows, 1);
  const jValues = jRange.getValues();

  const richTextValues = [];
  for (let i = 0; i < numRows; i++) {
    let jText = String(jValues[i][0]).trim();
    if (jText === "") {
      const district = String(bValues[i][0]).trim();
      const rawAddr = String(dValues[i][0]).trim();
      if (rawAddr !== "") {
        const firstSegment = rawAddr.split(/[與及、,(（]/)[0].trim();
        const match = firstSegment.match(/^.*[號巷街路]/);
        const cleanedAddr = match ? match[0] : firstSegment;
        jText = "台北市" + district + cleanedAddr;
      }
    }
    if (jText !== "") {
      const mapUrl = "https://www.google.com/maps/search/?api=1&query=" + encodeURIComponent(jText);
      const richText = SpreadsheetApp.newRichTextValue().setText(jText).setLinkUrl(mapUrl).build();
      richTextValues.push([richText]);
    } else {
      richTextValues.push([SpreadsheetApp.newRichTextValue().setText("").build()]);
    }
  }
  jRange.setRichTextValues(richTextValues);
}

function compareNewAndOldData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const newSheet = ss.getSheetByName("新資料");
  const oldSheet = ss.getSheetByName("舊資料");
  const resultSheet = ss.getSheetByName("比對後");
  if (!newSheet || !oldSheet || !resultSheet) return;

  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy/MM/dd");
  const newLastRow = newSheet.getLastRow();
  const newData = newLastRow >= 2 ? newSheet.getRange(2, 1, newLastRow - 1, 6).getValues() : [];

  const setNewKeys = new Set();
  for (let i = 0; i < newData.length; i++) {
    const rowKey = newData[i].map(val => String(val).trim()).join("_");
    if (rowKey !== "_ _ _ _ _") setNewKeys.add(rowKey);
  }

  const oldLastRow = oldSheet.getLastRow();
  const oldData = oldLastRow >= 2 ? oldSheet.getRange(2, 1, oldLastRow - 1, 11).getValues() : [];
  const resultRows = [];
  for (let i = 0; i < oldData.length; i++) {
    const oldRow = oldData[i];
    const rowKey = oldRow.slice(0, 6).map(val => String(val).trim()).join("_");
    if (rowKey !== "_ _ _ _ _" && !setNewKeys.has(rowKey)) {
      resultRows.push([todayStr, "刪除", ...oldRow]);
    }
  }

  if (resultRows.length > 0) {
    const startRow = resultSheet.getLastRow() + 1;
    resultSheet.getRange(startRow, 1, resultRows.length, resultRows[0].length).setValues(resultRows);
  }
  SpreadsheetApp.flush();
}