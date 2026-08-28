/**
 * ==========================================
 * 04C_Render_Sync.gs
 * 自動同期・条件付き書式・onEditイベント（統合版）
 * 既存のシフト作成 ＋ 新規の横長構想ボード 両対応
 * 読み取り位置ズレ修正・不要プルダウン削除版
 * ==========================================
 */

function onEdit(e) {
  if (!e) return;
  const range = e.range;
  const sheet = range.getSheet();
  const sheetName = sheet.getName();

  try {
    if (typeof CONFIG !== 'undefined') {
      if (sheetName === CONFIG.SETTING_SHEET_NAME || sheetName === CONFIG.TEMPLATE_SHEET_NAME) return;
    }
  } catch(err) {}
  if (sheetName === "🗂️シフト目次") return;

  const row = range.getRow();
  const col = range.getColumn();
  
  // ★ 修正：シート名が横展開の構想ボードかどうかを先に判定
  const isBoard = /^\d{4}(上期|下期|構想)$/.test(sheetName);

  if (isBoard) {
    // ----------------------------------------------------
    // 2. 新機能：シフト構想ボード（完全横展開版）の処理
    // 構想ボードの時は、この「handleBoardEdit」のみを実行し、既存機能へは絶対に流さない
    // ----------------------------------------------------
    handleBoardEdit(sheet, row, col);

  } else {
    // ----------------------------------------------------
    // 1. 既存の機能：各拠点の「〇〇月シフト」シートの処理
    // 構想ボード以外の通常シート（縦型）の時のみ、こちらの古い同期処理を実行する
    // ----------------------------------------------------
    if (col >= 4 && col <= 10) {
      const labels = sheet.getRange(row, 1, 1, 3).getValues()[0];
      const rowLabelA = String(labels[0]).trim();
      
      if (rowLabelA === "常勤医師" || rowLabelA === "非常勤医師" || rowLabelA === "先行応募" || rowLabelA === "先行応募医師") {
        if (typeof syncSheetIndependent === 'function') syncSheetIndependent(sheet);
      }
    }
  }
}

/**
 * 構想ボード専用：編集された拠点ブロックだけを高速で更新する
 */
function handleBoardEdit(sheet, row, col) {
  // 編集された列から、その拠点の開始列(A列相当)を特定（16列間隔）
  const blockCol = Math.floor((col - 1) / 16) * 16 + 1;
  
  const label = String(sheet.getRange(row, blockCol).getValue()).trim();
  
  if (label === "先行応募" || label === "常勤医師" || label === "非常勤医師") {
    
    // 先行応募の行(基準行)を特定
    let sRow = row;
    if (label === "常勤医師") sRow = row - 1;
    if (label === "非常勤医師") sRow = row - 2;
    
    // ★ 修正：B列〜H列（名前欄・7マス分）のデータを正しく取得 (blockCol + 1)
    const senkouRange = sheet.getRange(sRow, blockCol + 1, 1, 7).getValues()[0];
    const joukinRange = sheet.getRange(sRow + 1, blockCol + 1, 1, 7).getValues()[0];
    const teikiRange  = sheet.getRange(sRow + 2, blockCol + 1, 1, 7).getValues()[0];
    
    const sNames = senkouRange.map(v => String(v).trim()).filter(Boolean);
    const jNames = joukinRange.map(v => String(v).trim()).filter(Boolean);
    const tNames = teikiRange.map(v => String(v).trim()).filter(Boolean);
    
    // ★ 修正：「休館日」「未開院」をプルダウンから削除
    const allNames = ["募集", ...jNames, ...tNames, ...sNames].filter(Boolean);
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(allNames, true).build();
    
    // 適用するグリッドの範囲 (D列〜O列、70行分)
    const gridStartRow = sRow + 5;
    const gridRange = sheet.getRange(gridStartRow, blockCol + 3, 70, 12);
    
    // プルダウン適用 (1診目、2診目の行のみ)
    const labelRange = sheet.getRange(sRow - 1, blockCol + 2, 76, 1).getValues();
    for (let r = 0; r < 76; r++) {
      const lbl = String(labelRange[r][0]).trim();
      if (lbl === "1診目" || lbl === "2診目") {
        sheet.getRange(sRow - 1 + r, blockCol + 3, 1, 12).setDataValidation(rule);
      }
    }
    
    // 条件付き書式の更新
    let rules = sheet.getConditionalFormatRules();
    rules = rules.filter(r => {
      const ranges = r.getRanges();
      if (ranges.length === 0) return true;
      const rStartRow = ranges[0].getRow();
      const rStartCol = ranges[0].getColumn();
      if (rStartRow === gridStartRow && rStartCol === blockCol + 3) return false;
      return true;
    });
    
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("募集").setBackground("#ffff00").setFontColor("#ff0000").setRanges([gridRange]).build());
    
    jNames.forEach(n => rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(n).setBackground("#fce5cd").setFontColor("#000000").setRanges([gridRange]).build()));
    tNames.forEach(n => rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(n).setBackground("#d9d2e9").setFontColor("#000000").setRanges([gridRange]).build()));
    sNames.forEach(n => rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(n).setBackground("#d9ead3").setFontColor("#000000").setRanges([gridRange]).build()));
    
    sheet.setConditionalFormatRules(rules);
  }
}

/**
 * 以下、既存システムの機能
 */
function applyMasterListToAll(sheet, joukinList, teikiList, senkouList) {
  const data = sheet.getDataRange().getValues();
  const maxRows = data.length;
  if (maxRows === 0) return;
  
  const finalJ = [...new Set(joukinList)];
  const finalT = [...new Set(teikiList)];
  const finalS = [...new Set(senkouList || [])];
  
  // ★ 既存機能側からも念のため「休館日」「未開院」を削除
  const dropdownList = ["募集", ...finalJ, ...finalT, ...finalS].filter(Boolean);
  const newRule = SpreadsheetApp.newDataValidation().requireValueInList(dropdownList, true).build();

  const joukinColor = "#fce5cd"; 
  const teikiColor  = "#d9d2e9"; 
  const senkouColor = "#d9ead3"; 
  const emptyColor  = "#ffffff"; 

  const fullDataRange = sheet.getRange(1, 4, maxRows, 12);
  const existingRules = fullDataRange.getDataValidations();
  let alignRanges = [];

  for (let r = 0; r < maxRows; r++) {
    let rowNum = r + 1;
    let labelA = String(data[r][0]).trim(); 
    let labelC = String(data[r][2]).trim(); 
    
    if (labelA === "常勤医師") {
      let vals = new Array(7).fill(""); let bgs = new Array(7).fill(emptyColor);
      for (let i = 0; i < finalJ.length && i < 7; i++) { vals[i] = finalJ[i]; bgs[i] = joukinColor; }
      sheet.getRange(rowNum, 4, 1, 7).setValues([vals]).setBackgrounds([bgs]).setHorizontalAlignment("left");
    } 
    else if (labelA === "非常勤医師") {
      let vals = new Array(7).fill(""); let bgs = new Array(7).fill(emptyColor);
      for (let i = 0; i < finalT.length && i < 7; i++) { vals[i] = finalT[i]; bgs[i] = teikiColor; }
      sheet.getRange(rowNum, 4, 1, 7).setValues([vals]).setBackgrounds([bgs]).setHorizontalAlignment("left");
    }
    
    if (labelC === "1診目" || labelC === "2診目") {
      for (let c = 0; c < 12; c++) {
        existingRules[r][c] = newRule;
      }
      alignRanges.push(`D${rowNum}:O${rowNum}`);
    }
  }

  fullDataRange.setDataValidations(existingRules);
  if (alignRanges.length > 0) {
    sheet.getRangeList(alignRanges).setHorizontalAlignment("left");
  }

  updateSheetWideCF(sheet, finalJ, finalT, finalS);
}

function syncSheetIndependent(sheet) {
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  
  let joukinList = [];
  let teikiList = [];
  let senkouList = [];

  for (let r = 0; r < data.length; r++) {
    let rowLabel = String(data[r][0]).trim(); 
    if (rowLabel === "常勤医師") {
      for (let c = 3; c <= 9; c++) {
        let name = String(data[r][c]).trim();
        if (name && name !== "undefined" && name !== "休") joukinList.push(name);
      }
    } else if (rowLabel === "非常勤医師") {
      for (let c = 3; c <= 9; c++) {
        let name = String(data[r][c]).trim();
        if (name && name !== "undefined" && name !== "休") teikiList.push(name);
      }
    } else if (rowLabel === "先行応募" || rowLabel === "先行応募医師") {
      for (let c = 3; c <= 9; c++) {
        let name = String(data[r][c]).trim();
        if (name && name !== "undefined" && name !== "休") senkouList.push(name);
      }
    }
  }

  applyMasterListToAll(sheet, joukinList, teikiList, senkouList);
}

function updateSheetWideCF(sheet, joukinList, teikiList, senkouList) {
  let rules = [];
  const maxRows = Math.max(sheet.getMaxRows(), 100);
  const targetRange = sheet.getRange(1, 4, maxRows, 12); 

  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("募集").setBackground("#ffff00").setFontColor("#ff0000").setRanges([targetRange]).build());
  
  joukinList.forEach(doc => {
    if(doc) rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(doc).setBackground("#fce5cd").setFontColor("#000000").setRanges([targetRange]).build());
  });
  
  teikiList.forEach(doc => {
    if(doc) rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(doc).setBackground("#d9d2e9").setFontColor("#000000").setRanges([targetRange]).build());
  });

  if(senkouList) {
    senkouList.forEach(doc => {
      if(doc) rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(doc).setBackground("#d9ead3").setFontColor("#000000").setRanges([targetRange]).build());
    });
  }
  
  sheet.setConditionalFormatRules(rules);
}