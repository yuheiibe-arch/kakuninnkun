/**
 * ==========================================
 * Section 1: バックエンド（コード.gs）
 * 最終完成版 ＋ シフト構想ボード合体版
 * ==========================================
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  // 1. 既存の「採用ツール」メニュー
  ui.createMenu('🌟 採用ツール')
    .addItem('起動', 'openAppUi')
    .addToUi();

  // 2. 今回追加する「シフト構想ボード」メニュー
  ui.createMenu('🌟 構想ボード')
    .addItem('ボード作成ツールを起動', 'showBoardDialog')
    .addToUi();
}

function showBoardDialog() {
  const html = HtmlService.createTemplateFromFile('Dialog_Board');
  const ui = html.evaluate().setWidth(400).setHeight(450);
  SpreadsheetApp.getUi().showModalDialog(ui, 'シフト構想ボード 作成ツール');
}

function processBoardGeneration(params) {
  console.log(`構想ボード生成開始: ${params.targetArea}エリア (基準日: ${params.snapshotDate})`);
  return `${params.targetArea} エリアのボード生成が完了しました！`;
}

function openAppUi() {
  const template = HtmlService.createTemplateFromFile('index');
  const htmlOutput = template.evaluate().setWidth(1400).setHeight(950);
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, '確認くん');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function cleanId(val) {
  if (!val) return "";
  return String(val).normalize("NFKC").replace(/\D/g, '');
}

function cleanString(val) {
  if (!val) return "";
  return String(val).normalize("NFKC").trim();
}

function getInitialData() {
  const result = { bases: [], wages: {}, busyShifts: [], years: [] };
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const datasetSheet = ss.getSheetByName('データセット');
  if (!datasetSheet) throw new Error('「データセット」シートが見つかりません。');
  const datasetData = datasetSheet.getDataRange().getValues();
  
  let regexUrl = "", wageUrl = "", wageSheetName = "", ishiUrl = "";

  for (let i = 1; i < datasetData.length; i++) {
    if (datasetData[i][0] === "正規表現") regexUrl = datasetData[i][1];
    if (datasetData[i][0] === "時給") { wageUrl = datasetData[i][1]; wageSheetName = datasetData[i][2]; }
    if (datasetData[i][0] === "医師情報") ishiUrl = datasetData[i][1]; 
  }

  const regexSs = SpreadsheetApp.openByUrl(regexUrl);
  const regexSheet = regexSs.getSheetByName('拠点名') || regexSs.getSheets()[0];
  const regexData = regexSheet.getDataRange().getValues();
  const rHeaders = regexData[0];

  const rNameIdx = rHeaders.indexOf("正規記載");
  const rIdIdx = rHeaders.indexOf("クリニックNo");
  const rGroupIdx = rHeaders.indexOf("拠点グループ");
  const rAreaIdx = rHeaders.indexOf("エリア");
  const rSubjIdx = rHeaders.indexOf("科目") > -1 ? rHeaders.indexOf("科目") : -1;
  const rOpenIdx = rHeaders.indexOf("開院日");

  const variationIndices = [];
  rHeaders.forEach((h, idx) => {
    if (String(h).includes("表記揺れ")) variationIndices.push(idx);
  });

  const variationMap = {};
  const activeClinicIds = [];

  for (let i = 1; i < regexData.length; i++) {
    const name = cleanString(regexData[i][rNameIdx]);
    const rawId = regexData[i][rIdIdx];
    const id = cleanId(rawId);
    const group = cleanString(regexData[i][rGroupIdx]);
    const area = cleanString(regexData[i][rAreaIdx]);
    const subj = rSubjIdx > -1 ? cleanString(regexData[i][rSubjIdx]) : "小児科";
    const openDate = regexData[i][rOpenIdx];

    if (!name) continue;

    let parsedOpenDate = null;
    if (openDate instanceof Date) {
      parsedOpenDate = Utilities.formatDate(openDate, "Asia/Tokyo", "yyyy-MM-dd");
    } else if (typeof openDate === 'string' && openDate.trim() !== '') {
      parsedOpenDate = openDate.replace(/\//g, '-');
    }

    let isHidden = (name === "MQC");

    variationIndices.forEach(vIdx => {
      const variation = cleanString(regexData[i][vIdx]);
      if (variation && variation !== name) variationMap[variation] = name;
    });

    let uiGroup = group || "未設定";
    if (uiGroup === "関東第一" || uiGroup === "関東第二") uiGroup = "東京";

    result.bases.push({ id: id, base: name, area: area || "不明", group: uiGroup, subj: subj, openDate: parsedOpenDate, isHidden: isHidden });
    if (id && !isHidden) activeClinicIds.push(id);
  }

  const sortedAliases = Object.keys(variationMap).sort((a, b) => b.length - a.length);

  const wageSs = SpreadsheetApp.openByUrl(wageUrl);
  const wageSheet = wageSheetName ? wageSs.getSheetByName(wageSheetName) : wageSs.getSheets()[0];
  const wageData = wageSheet.getDataRange().getValues();
  const wHeaders = wageData[0];

  const wIdIdx = wHeaders.indexOf("クリニックID");
  const wSubjIdx = wHeaders.indexOf("科目");
  const wWdAm = wHeaders.indexOf("平日_午前"); const wWdPm = wHeaders.indexOf("平日_午後"); const wWdNt = wHeaders.indexOf("平日_夜間");
  const wSaAm = wHeaders.indexOf("土曜_午前"); const wSaPm = wHeaders.indexOf("土曜_午後"); const wSaNt = wHeaders.indexOf("土曜_夜間");
  const wSuAm = wHeaders.indexOf("日祝_午前"); const wSuPm = wHeaders.indexOf("日祝_午後"); const wSuNt = wHeaders.indexOf("日祝_夜間");

  for (let i = 1; i < wageData.length; i++) {
    const wId = cleanId(wageData[i][wIdIdx]);
    const subj = cleanString(wageData[i][wSubjIdx]) || "小児科";
    if (!wId || !activeClinicIds.includes(wId)) continue;
    if (!result.wages[wId]) result.wages[wId] = {};
    result.wages[wId][subj] = {
      weekday: { am: wageData[i][wWdAm], pm: wageData[i][wWdPm], nt: wageData[i][wWdNt] },
      saturday: { am: wageData[i][wSaAm], pm: wageData[i][wSaPm], nt: wageData[i][wSaNt] },
      sunday: { am: wageData[i][wSuAm], pm: wageData[i][wSuPm], nt: wageData[i][wSuNt] }
    };
  }

  if (ishiUrl) {
    try {
      const extSs = SpreadsheetApp.openByUrl(ishiUrl);
      analyzeCurrentSchedules(extSs, result, variationMap, sortedAliases);
    } catch (e) {
      console.error("医師情報ファイルの読み込みに失敗しました: " + e.message);
    }
  }

  return result;
}

function analyzeCurrentSchedules(extSs, result, variationMap, sortedAliases) {
  const allSheets = extSs.getSheets();
  const yearSet = new Set();
  
  const timeRegex = /(?:第\d[・\d]*)?[^\d]*?([月火水木金土日])(?:曜|曜日)[^\d]*?(\d{1,2})[:時]\d{0,2}\s*[～~-〜]\s*(\d{1,2})[:時]\d{0,2}/g;
  const periodRegex = /(20\d{2})[\/\-年]([0-1]?\d)[\/\-月]([0-3]?\d)日?\s*[～~-〜]\s*(20\d{2})[\/\-年]([0-1]?\d)[\/\-月]([0-3]?\d)日?/g;
  const MIN_YEAR = 2025;

  allSheets.forEach(sheet => {
    const sheetName = cleanString(sheet.getName());
    const match = sheetName.match(/(常勤|定期非常勤|非常勤).*?(\d{4})/);
    if (!match) return;

    let type = match[1]; 
    if (type === "非常勤") type = "定期非常勤"; 
    const sheetYear = match[2]; 

    const data = sheet.getDataRange().getDisplayValues();
    if (data.length < 2) return;

    let nameIdx = -1, noteIdx = -1, retireIdx = -1, subjIdx = -1, startRow = 1;
    for (let r = 0; r < Math.min(5, data.length); r++) {
      nameIdx = data[r].findIndex(h => typeof h === 'string' && (h.includes("医師名") || h.includes("氏名")));
      noteIdx = data[r].findIndex(h => typeof h === 'string' && (h.includes("勤務備考（休憩あり）") || h.includes("勤務備考")));
      retireIdx = data[r].findIndex(h => typeof h === 'string' && h.includes("退職日"));
      subjIdx = data[r].findIndex(h => typeof h === 'string' && (h.includes("専門") || h.includes("科目")));

      if (nameIdx !== -1 && noteIdx !== -1) {
        startRow = r + 1;
        break;
      }
    }
    
    if (nameIdx === -1 || noteIdx === -1) return; 

    for (let i = startRow; i < data.length; i++) {
      const docName = cleanString(data[i][nameIdx]);
      let note = String(data[i][noteIdx]).normalize("NFKC"); 
      const originalRawNote = note;
      const docSpecialty = subjIdx !== -1 ? cleanString(data[i][subjIdx]) : "";
      
      if (!docName || !note || note.includes("URL") || note.includes("別表参照")) continue;

      sortedAliases.forEach(alias => {
        note = note.split(alias).join(variationMap[alias]);
      });

      const periodMatches = [...note.matchAll(periodRegex)];
      const hasOnlyOnePeriod = periodMatches.length === 1;
      const isPartTime = type.includes("非常勤");

      let retireDateParsed = null;
      if (retireIdx !== -1) {
        const retireStr = cleanString(data[i][retireIdx]);
        const rm = retireStr.match(/(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})/);
        if (rm) {
          retireDateParsed = `${rm[1]}-${rm[2].padStart(2, '0')}-${rm[3].padStart(2, '0')}`;
        }
      }

      let mentionedBases = result.bases.filter(b => note.includes(b.base));
      if (mentionedBases.length === 0) continue;

      let m;
      timeRegex.lastIndex = 0; 
      while ((m = timeRegex.exec(note)) !== null) {
        let matchEndIdx = timeRegex.lastIndex;
        
        let targetBaseName = mentionedBases[0].base;
        let latestPos = -1;
        
        if (mentionedBases.length > 1) {
          let bestBase = mentionedBases[0].base;
          for (let b of mentionedBases) {
            let pos = note.lastIndexOf(b.base, matchEndIdx);
            if (pos > latestPos) {
              latestPos = pos;
              bestBase = b.base;
            }
          }
          targetBaseName = bestBase;
        } else {
          latestPos = note.lastIndexOf(targetBaseName, matchEndIdx);
        }

        if (targetBaseName === "MQC") continue;

        if (targetBaseName === "亀有" || targetBaseName === "北葛西") {
          if (docSpecialty.includes("内科")) {
            targetBaseName = targetBaseName + "内科"; 
          }
        }

        let shiftStartYear = sheetYear; 
        let shiftStart = null;
        let shiftEnd = null; 
        
        let textBeforeMatch = note.substring(0, matchEndIdx);
        let pMatch;
        periodRegex.lastIndex = 0;
        
        while ((pMatch = periodRegex.exec(textBeforeMatch)) !== null) {
          shiftStartYear = pMatch[1]; 
          shiftStart = `${pMatch[1]}-${pMatch[2].padStart(2, '0')}-${pMatch[3].padStart(2, '0')}`;
          shiftEnd = `${pMatch[4]}-${pMatch[5].padStart(2, '0')}-${pMatch[6].padStart(2, '0')}`;
        }

        if (isPartTime && hasOnlyOnePeriod && !retireDateParsed) {
          shiftEnd = null;
        }

        let endYear = shiftEnd ? parseInt(shiftEnd.split('-')[0], 10) : parseInt(shiftStartYear, 10);
        let startY = parseInt(shiftStartYear, 10);
        if (startY < MIN_YEAR) startY = MIN_YEAR;
        if (!shiftEnd) endYear = startY + 1; 

        for (let y = startY; y <= endYear; y++) {
          yearSet.add(String(y));
          result.busyShifts.push({
            year: String(y),
            base: targetBaseName,
            day: m[1], 
            startH: parseInt(m[2], 10),
            endH: parseInt(m[3], 10),
            note: `${type}: ${docName}先生`,
            rawNote: originalRawNote,
            retireDate: retireDateParsed,
            shiftStart: shiftStart, 
            shiftEnd: shiftEnd
          });
        }
      }
    }
  });

  result.years = Array.from(yearSet).sort((a, b) => b - a);
  if (result.years.length === 0) result.years = ["2026"];
}

function sendToChatwork(roomId, messageText) {
  try {
    const props = PropertiesService.getScriptProperties();
    const apiKey = props.getProperty('CHATWORK_API_KEY');
    if (!apiKey) return { success: false, message: "ChatworkのAPIキーが設定されていません。" };
    const url = `https://api.chatwork.com/v2/rooms/${roomId}/messages`;
    const options = { method: 'post', headers: { 'X-ChatWorkToken': apiKey }, payload: { body: messageText } };
    const response = UrlFetchApp.fetch(url, options);
    if (response.getResponseCode() === 200) return { success: true, message: "Chatworkへ送信しました！" };
    return { success: false, message: "送信失敗: " + response.getContentText() };
  } catch (e) { return { success: false, message: "通信エラー: " + e.message }; }
}

function generatePdfReport(payload) {
  try {
    const folderId = "1ES_SUJlZF9Y9xrirdc2WjLOcNvZpe0R8";
    const folder = DriveApp.getFolderById(folderId);
    const docName = payload.docName || "氏名未入力";
    const tempDoc = DocumentApp.create(`【シフト提案書】${docName}先生`);
    const body = tempDoc.getBody();

    const titleStyle = {};
    titleStyle[DocumentApp.Attribute.FONT_SIZE] = 18;
    titleStyle[DocumentApp.Attribute.BOLD] = true;
    titleStyle[DocumentApp.Attribute.HORIZONTAL_ALIGNMENT] = DocumentApp.HorizontalAlignment.CENTER;

    const headerStyle = {};
    headerStyle[DocumentApp.Attribute.FONT_SIZE] = 11;
    headerStyle[DocumentApp.Attribute.BOLD] = true;
    headerStyle[DocumentApp.Attribute.FOREGROUND_COLOR] = '#FFFFFF';
    headerStyle[DocumentApp.Attribute.BACKGROUND_COLOR] = '#4F81BD';
    
    const rowStyle = {};
    rowStyle[DocumentApp.Attribute.FONT_SIZE] = 11;

    body.insertParagraph(0, `シフト提案・採用シミュレーション`).setAttributes(titleStyle);
    body.appendParagraph(`\n作成日: ${Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy年MM月dd日")}`).setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
    body.appendParagraph(`対象医師: ${docName} 先生\n`).setHeading(DocumentApp.ParagraphHeading.HEADING2);

    body.appendParagraph(`■ 確定シフト (${payload.empType})`).setHeading(DocumentApp.ParagraphHeading.HEADING3);
    body.appendParagraph(`契約期間: ${payload.period}`);
    body.appendParagraph(`特記事項: 祝日勤務 ${payload.hol} ／ 年末年始勤務 ${payload.ny}\n`);

    if (payload.shifts && payload.shifts.length > 0) {
      const shiftTableData = [['拠点名', '曜日', '勤務時間', '実働']];
      payload.shifts.forEach(s => {
        shiftTableData.push([s.base, `${s.day}曜日`, s.time, `${s.hours}h`]);
      });
      
      const table = body.appendTable(shiftTableData);
      const headerRow = table.getRow(0);
      for (let i = 0; i < headerRow.getNumCells(); i++) {
        headerRow.getCell(i).setAttributes(headerStyle);
      }
      for (let i = 1; i < table.getNumRows(); i++) {
        const row = table.getRow(i);
        for (let j = 0; j < row.getNumCells(); j++) {
          row.getCell(j).setAttributes(rowStyle);
        }
      }
      table.setColumnWidth(0, 170);
      table.setColumnWidth(1, 60);
      table.setColumnWidth(2, 130);
      table.setColumnWidth(3, 50);
    } else {
      body.appendParagraph(`（シフトが選択されていません）\n`);
    }

    let costHeading = `\n\n■ コストシミュレーション`;
    if (payload.empType === "常勤") {
      costHeading += `（月間・年間想定）`;
    } else {
      costHeading += `（週間・月間想定）`;
    }
    body.appendParagraph(costHeading).setHeading(DocumentApp.ParagraphHeading.HEADING3);
    
    if (payload.empType === "常勤") {
      const costTableData = [
        ['項目', '月間コスト', '年間コスト'],
        ['採用維持コスト', payload.costs.mMaintain, payload.costs.yMaintain]
      ];
      
      if (payload.costs.mManager) {
        costTableData.push(['管理医師手当', payload.costs.mManager, payload.costs.yManager]);
      }
      if (payload.costs.mSurplus && payload.costs.mSurplus !== "¥ 0") {
        costTableData.push(['余剰コスト (被り)', payload.costs.mSurplus, payload.costs.ySurplus]);
      }
      
      costTableData.push(['スポット代替時', payload.costs.mSpot, payload.costs.ySpot || ' - ']);
      costTableData.push([payload.costs.mDiffLabel || '差分メリット', payload.costs.mDiff, payload.costs.yDiff]);
      
      const cTable = body.appendTable(costTableData);
      const cHeaderRow = cTable.getRow(0);
      for (let i = 0; i < cHeaderRow.getNumCells(); i++) {
        cHeaderRow.getCell(i).setAttributes(headerStyle);
      }
      
      const diffRowIdx = costTableData.length - 1;
      const diffRow = cTable.getRow(diffRowIdx);
      const isMinus = (payload.costs.mDiffLabel && payload.costs.mDiffLabel.includes('持出'));
      const highlightColor = isMinus ? '#CC0000' : '#2563eb';
      
      for (let i = 0; i < diffRow.getNumCells(); i++) {
        diffRow.getCell(i).setForegroundColor(highlightColor).setBold(true).setAttributes(rowStyle);
      }
      
      cTable.setColumnWidth(0, 160);
      cTable.setColumnWidth(1, 130);
      cTable.setColumnWidth(2, 130);

    } else {
      const costTableData = [
        ['項目', '金額'],
        ['週間 コスト', payload.costs.wPart]
      ];
      if (payload.costs.wSurplus && payload.costs.wSurplus !== "¥ 0") {
        costTableData.push(['週間 余剰コスト(被り)', payload.costs.wSurplus]);
      }
      costTableData.push(['月間 コスト (4.33週)', payload.costs.mPart]);
      if (payload.costs.mSurplus && payload.costs.mSurplus !== "¥ 0") {
        costTableData.push(['月間 余剰コスト(被り)', payload.costs.mSurplus]);
      }
      
      const cTable = body.appendTable(costTableData);
      const cHeaderRow = cTable.getRow(0);
      for (let i = 0; i < cHeaderRow.getNumCells(); i++) {
        cHeaderRow.getCell(i).setAttributes(headerStyle);
      }
      cTable.setColumnWidth(0, 160);
      cTable.setColumnWidth(1, 130);
    }
    
    body.appendParagraph(`\n※ 本シミュレーションは時給表に基づく概算です。（月間＝週×4.33週、年間＝月間×12ヶ月として算出）`).setFontSize(10).setForegroundColor('#64748b');

    if (payload.coverage && payload.coverage.basesData && payload.coverage.basesData.length > 0) {
      body.appendParagraph(`\n\n■ 採用構成比シミュレーション（1診時換算 / 北葛西63h・他70h）`).setHeading(DocumentApp.ParagraphHeading.HEADING3);
      
      payload.coverage.basesData.forEach(b => {
        body.appendParagraph(`\n【${b.name}】 計${b.req}時間`).setBold(true);
        const covTable = [
          ['状態', '常勤 (FT)', '定期非常勤 (PT)', '超募集 (スポット)'],
          ['採用前', `${b.before.ft}h (${b.before.ftRatio}%)`, `${b.before.pt}h (${b.before.ptRatio}%)`, `${b.before.spot}h (${b.before.spotRatio}%)`],
          ['採用後', `${b.after.ft}h (${b.after.ftRatio}%)`, `${b.after.pt}h (${b.after.ptRatio}%)`, `${b.after.spot}h (${b.after.spotRatio}%)`]
        ];
        const covTableDoc = body.appendTable(covTable);
        for (let i = 0; i < covTableDoc.getRow(0).getNumCells(); i++) covTableDoc.getRow(0).getCell(i).setAttributes(headerStyle);
        
        body.appendParagraph(`⇒ 拠点スポット削減: -${b.spotDrop}h (削減率: ${b.spotDropRatio}%)\n`).setForegroundColor('#059669').setBold(true);
      });
      
      body.appendParagraph(`🔥 総スポット削減: -${payload.coverage.totalSpotDrop}h`).setForegroundColor('#CC0000').setBold(true);
    }

    if (payload.ignoredText) {
      body.appendParagraph(`\n\n${payload.ignoredText}`).setFontSize(10).setForegroundColor('#b91c1c').setBold(true);
    }

    tempDoc.saveAndClose();
    const pdfBlob = tempDoc.getAs(MimeType.PDF);
    const pdfFile = folder.createFile(pdfBlob);
    DriveApp.getFileById(tempDoc.getId()).setTrashed(true);
    
    return { success: true, downloadUrl: pdfFile.getUrl() };
  } catch (e) { 
    return { success: false, message: "PDF生成エラー: " + e.message }; 
  }
}