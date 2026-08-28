/**
 * ==========================================
 * 🌟 99_Board_Backend.gs
 * シフト構想ボード 生成エンジン（本番用・完全横展開版）
 * UIからのリクエストを受け取り、全更新・部分更新を自動判別します
 * ==========================================
 */

function processBoardGeneration(params) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 1. スナップショット（基準日）と対象シート名の決定
    const snapDate = new Date(params.snapshotDate);
    const snapYear = snapDate.getFullYear();
    const snapMonth = snapDate.getMonth() + 1; 
    
    const dateParts = params.snapshotDate.split("-");
    const snapshotStr = `${dateParts[0]}年${parseInt(dateParts[1], 10)}月${parseInt(dateParts[2], 10)}日現在`;
    
    let sheetName = "";
    let targetSenkouMonth = "";
    
    if (snapMonth === 10) { sheetName = `${snapYear}下期`; targetSenkouMonth = `${snapYear}/10`; }
    else if (snapMonth === 3 || snapMonth === 4) { sheetName = `${snapYear}上期`; targetSenkouMonth = `${snapYear}/0${snapMonth}`; }
    else { sheetName = `${snapYear}構想`; targetSenkouMonth = `${snapYear}/${('0' + snapMonth).slice(-2)}`; }

    // 2. シートの準備と初期化判定
    let targetSheet = ss.getSheetByName(sheetName);
    if (!targetSheet) targetSheet = ss.insertSheet(sheetName);
    
    if (params.isFirst) {
      targetSheet.clear();
      targetSheet.clearConditionalFormatRules();
    }
    
    const templateSheet = ss.getSheetByName("テンプレート");
    if (!templateSheet) throw new Error("「テンプレート」シートが見つかりません。");

    // 3. 拠点マスタの取得と開院日の特定（列ズレ防止の動的取得）
    const mapSs = SpreadsheetApp.openByUrl('https://docs.google.com/spreadsheets/d/14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs/edit');
    const mapData = mapSs.getSheetByName("拠点名").getDataRange().getValues();
    const targetLocs = [];
    const locOpenDates = {}; 
    
    const mapHeaders = mapData[0];
    const groupIdx = mapHeaders.indexOf("拠点グループ");
    const areaIdx = mapHeaders.indexOf("エリア");
    const openIdx = mapHeaders.indexOf("開院日");
    
    for (let i = 1; i < mapData.length; i++) {
      const locName = String(mapData[i][0]).trim();
      const group = groupIdx !== -1 ? String(mapData[i][groupIdx]).trim() : "";
      const area = areaIdx !== -1 ? String(mapData[i][areaIdx]).trim() : "";
      const openDateVal = openIdx !== -1 ? mapData[i][openIdx] : null;
      
      if (!locName || locName.toUpperCase() === "MQC") continue;
      
      let mappedArea = "その他";
      if (group === "関東第一" || group === "関東第二" || area.includes("東京")) mappedArea = "東京";
      else if (group.includes("埼玉") || area.includes("埼玉")) mappedArea = "埼玉";
      else if (group.includes("神奈川") || area.includes("神奈川")) mappedArea = "神奈川";
      else if (group.includes("千葉") || area.includes("千葉")) mappedArea = "千葉";
      else if (group.includes("茨城") || area.includes("茨城")) mappedArea = "茨城";
      else if (group.includes("関西") || group.includes("大阪") || area.includes("関西")) mappedArea = "関西";
      
      if (mappedArea === params.targetArea) {
        if (locName === "亀有" || locName === "北葛西") {
          targetLocs.push(`${locName}（内科）`);
          targetLocs.push(`${locName}（小児科）`);
          if (openDateVal) {
            let oDate = openDateVal instanceof Date ? openDateVal : new Date(openDateVal);
            if (!isNaN(oDate.getTime())) {
              locOpenDates[`${locName}（内科）`] = oDate;
              locOpenDates[`${locName}（小児科）`] = oDate;
            }
          }
        } else {
          targetLocs.push(locName);
          if (openDateVal) {
            let oDate = openDateVal instanceof Date ? openDateVal : new Date(openDateVal);
            if (!isNaN(oDate.getTime())) {
              locOpenDates[locName] = oDate;
            }
          }
        }
      }
    }
    
    if (targetLocs.length === 0) return `${params.targetArea}エリアの拠点はありませんでした。`;

    const parseShifts = (note, targetLoc, docSubject) => {
      const shifts = [];
      let cleanLoc = targetLoc.replace(/[（\(\)）]?(内科|小児科)[\)）]?/g, "").trim();
      let category = targetLoc.includes("内科") ? "内科" : "小児科";
      
      const regex = /【(.*?)】\s*(毎週|[第1-5１-５・、,，\s]+)?週?(月|火|水|木|金|土|日)曜(?:日)?[:：]?\s*(\d{1,2})[:：](\d{2})\s*[～~-]\s*(\d{1,2})[:：](\d{2})/g;
      let match;
      
      while ((match = regex.exec(note)) !== null) {
        let locRaw = match[1].trim();
        let cleanLocRaw = locRaw.replace(/[（\(\)）]?(内科|小児科)[\)）]?/g, "").trim();
        
        // 浦和と南浦和などの混同を防ぐための厳格一致
        const rawLocs = cleanLocRaw.split(/[・、,]/).map(s => s.trim());
        let matched = false;
        for (let rLoc of rawLocs) {
          if (rLoc === cleanLoc || rLoc.includes(cleanLoc) || cleanLoc.includes(rLoc)) {
             if (cleanLoc === "浦和" && (rLoc.includes("南浦和") || rLoc.includes("武蔵浦和"))) continue;
             if (cleanLoc === "川口" && rLoc.includes("西川口")) continue;
             if (cleanLoc === "葛西" && (rLoc.includes("西葛西") || rLoc.includes("北葛西"))) continue;
             matched = true;
             break;
          }
        }
        if (!matched) continue;

        if (cleanLoc === "亀有" || cleanLoc === "北葛西") {
          let otherCategory = category === "内科" ? "小児科" : "内科";
          let isSubjectMatch = docSubject && docSubject.includes(category);
          let isOtherSubjectMatch = docSubject && docSubject.includes(otherCategory);
          let isBoxMatch = locRaw.includes(category);
          let isOtherBoxMatch = locRaw.includes(otherCategory);
          
          if (isOtherBoxMatch && !isBoxMatch) continue;
          if (!isBoxMatch && (!isSubjectMatch && (isOtherSubjectMatch || note.includes(otherCategory)))) continue;
        }

        let freqStr = match[2] || "毎週";
        let dow = match[3];
        let sH = parseInt(match[4], 10);
        let eH = parseInt(match[6], 10);
        let weeks = [];
        if (freqStr.includes("毎週")) weeks = [1, 2, 3, 4, 5];
        else {
          let m = freqStr.match(/[1-5１-５]/g);
          if (m) weeks = m.map(v => parseInt(v.replace(/[１-５]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0)), 10));
          else weeks = [1, 2, 3, 4, 5];
        }
        shifts.push({ dow, weeks, sH, eH });
      }
      return shifts;
    };

    // 4. 医師マスタの取得とシフト抽出
    const ishiSs = SpreadsheetApp.openByUrl('https://docs.google.com/spreadsheets/d/1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA/edit');
    const locDocs = {};
    targetLocs.forEach(loc => locDocs[loc] = { joukin: [], teiki: [], senkou: [] });
    
    ["常勤", "定期非常勤"].forEach(type => {
      const mSheet = ishiSs.getSheetByName(`${type}${params.targetYear}年度`);
      if (!mSheet) return;
      const mData = mSheet.getDataRange().getValues();
      const headers = mData[0].map(h => String(h).replace(/[\s ]+/g, ""));
      const nameIdx = headers.findIndex(h => h.includes("氏名") || h.includes("医師名"));
      const joinIdx = headers.findIndex(h => h.includes("入職日"));
      const retireIdx = headers.findIndex(h => h.includes("退職日"));
      const noteIdx = headers.findIndex(h => h.includes("勤務備考"));
      const subjIdx = headers.findIndex(h => h.includes("専門") || h.includes("科目"));
      
      if (nameIdx === -1 || noteIdx === -1) return;
      
      for (let i = 1; i < mData.length; i++) {
        const docName = String(mData[i][nameIdx]).replace(/先生$/, "").replace(/[\s ]+/g, "").trim();
        const note = String(mData[i][noteIdx]);
        const docSubject = subjIdx !== -1 ? String(mData[i][subjIdx]).trim() : "";
        if (!docName || !note) continue;
        
        let joinDate = null, retireDate = null;
        if (joinIdx !== -1 && mData[i][joinIdx]) joinDate = new Date(mData[i][joinIdx]);
        if (retireIdx !== -1 && mData[i][retireIdx]) retireDate = new Date(mData[i][retireIdx]);
        
        if (retireDate && !isNaN(retireDate.getTime()) && retireDate < snapDate) continue;
        
        let isFutureJoin = false;
        let joinDateStr = "";
        if (joinDate && !isNaN(joinDate.getTime()) && joinDate > snapDate) {
          isFutureJoin = true;
          joinDateStr = Utilities.formatDate(joinDate, Session.getScriptTimeZone(), "yyyy/MM/dd");
        }
        
        targetLocs.forEach(loc => {
          let cleanLoc = loc.replace(/[（\(\)）]?(内科|小児科)[\)）]?/g, "").trim();
          
          if (note.includes(cleanLoc)) {
            // ★既存医師のスライド（異動）検知
            let moveMemos = [];
            let isFutureMoveIn = false;
            let lines = note.split('\n');
            for (let line of lines) {
               if (line.includes(cleanLoc) && (line.includes("より") || line.includes("から") || line.includes("以降") || line.includes("予定") || line.includes("へ") || line.includes("まで"))) {
                   let dMatch = line.match(/(20\d{2})[\/\-年]([0-1]?\d)[\/\-月]([0-3]?\d)/);
                   if (dMatch) {
                       let d = new Date(parseInt(dMatch[1]), parseInt(dMatch[2]) - 1, parseInt(dMatch[3]));
                       moveMemos.push(`${docName}医師: ${line.trim()}`);
                       if (d > snapDate && !line.includes("まで")) {
                           isFutureMoveIn = true;
                       }
                   }
               }
            }

            const isFuture = isFutureJoin || isFutureMoveIn;
            const shifts = parseShifts(note, loc, docSubject);
            
            if (shifts.length > 0 || moveMemos.length > 0) {
              let pushData = { name: docName, isFuture, joinDateStr, isFutureJoin, moveMemos, shifts };
              if (type === "常勤") locDocs[loc].joukin.push(pushData);
              else locDocs[loc].teiki.push(pushData);
            }
          }
        });
      }
    });
    
    // 5. 先行応募の取得とシフト抽出
    const senkouSheet = ss.getSheetByName("先行応募");
    if (senkouSheet) {
      const sData = senkouSheet.getDataRange().getValues();
      const dowNames = ["日", "月", "火", "水", "木", "金", "土"];
      for (let i = 1; i < sData.length; i++) {
        const dVal = sData[i][0];
        if (!dVal) continue;
        const dObj = new Date(dVal);
        if (isNaN(dObj.getTime())) continue;
        if (Utilities.formatDate(dObj, Session.getScriptTimeZone(), "yyyy/MM") !== targetSenkouMonth) continue;
        
        const rawLoc = String(sData[i][4]);
        const docName = String(sData[i][5]).replace(/先生$/, "").replace(/[\s ]+/g, "").trim();
        if (!docName) continue;
        
        const startTime = sData[i][2];
        const endTime = sData[i][3];
        let sH = 9, eH = 18;
        if (startTime instanceof Date) sH = startTime.getHours();
        else sH = parseInt(String(startTime).split(":")[0], 10) || 9;
        if (endTime instanceof Date) eH = endTime.getHours();
        else eH = parseInt(String(endTime).split(":")[0], 10) || 18;
        
        const dow = dowNames[dObj.getDay()];
        const week = Math.ceil(dObj.getDate() / 7);
        
        targetLocs.forEach(loc => {
          let cleanLoc = loc.replace(/[（\(\)）]?(内科|小児科)[\)）]?/g, "").trim();
          let category = loc.includes("内科") ? "内科" : "小児科";
          let cleanLocRaw = rawLoc.replace(/[（\(\)）]?(内科|小児科)[\)）]?/g, "").trim();
          
          if (cleanLocRaw === cleanLoc || cleanLoc.includes(cleanLocRaw)) {
            if (cleanLoc === "亀有" || cleanLoc === "北葛西") {
               let otherCategory = category === "内科" ? "小児科" : "内科";
               if (rawLoc.includes(otherCategory) && !rawLoc.includes(category)) return;
            }
            locDocs[loc].senkou.push({ name: docName, isFuture: false, shifts: [{ dow, weeks: [week], sH, eH }] });
          }
        });
      }
    }
    
    // 6. ★ 完全横展開のための列計算（古いエリアの列削除と挿入）
    const searchHeader = `▼ ${params.targetArea}エリア`;
    const maxC = targetSheet.getMaxColumns();
    const headerRow = maxC > 0 ? targetSheet.getRange(1, 1, 1, maxC).getDisplayValues()[0] : [];
    
    let startCol = -1, endCol = -1;
    for (let c = 0; c < headerRow.length; c++) {
      const val = String(headerRow[c]).trim();
      if (val === searchHeader) {
        startCol = c + 1;
      } else if (startCol !== -1 && val.startsWith("▼ ") && val.endsWith("エリア")) {
        endCol = c; 
        break;
      }
    }
    if (startCol !== -1 && endCol === -1) endCol = maxC;
    
    let cIter = 1;
    const numNewCols = targetLocs.length * 16;
    
    if (startCol !== -1) {
      targetSheet.insertColumnsBefore(startCol, numNewCols);
      targetSheet.deleteColumns(startCol + numNewCols, endCol - startCol + 1);
      cIter = startCol;
    } else {
      let trueLastCol = targetSheet.getLastColumn();
      if (trueLastCol === 0) {
        cIter = 1;
      } else {
        cIter = Math.floor((trueLastCol - 1) / 16) * 16 + 17;
      }
      const neededCols = cIter + numNewCols - 1;
      if (targetSheet.getMaxColumns() < neededCols) {
        targetSheet.insertColumnsAfter(targetSheet.getMaxColumns(), neededCols - targetSheet.getMaxColumns());
      }
    }

    // 7. 物理的な行の最適化（全体を78行に制限）
    const baseRow = 1;
    if (targetSheet.getMaxRows() < 78) targetSheet.insertRowsAfter(targetSheet.getMaxRows(), 78 - targetSheet.getMaxRows());

    // 8. 描画とグリッド配置
    targetSheet.getRange(baseRow, cIter).setValue(searchHeader).setBackground("#efefef").setFontWeight("bold").setFontSize(14);
    targetSheet.getRange(baseRow, cIter + 2).setValue(`※${snapshotStr}`).setFontColor("#666666").setFontSize(10).setVerticalAlignment("bottom");
               
    const tempRange = templateSheet.getRange(1, 1, 76, 15);
    let cfRules = targetSheet.getConditionalFormatRules();
    
    cfRules = cfRules.filter(r => {
      const ranges = r.getRanges();
      if (ranges.length === 0) return true;
      const rCol = ranges[0].getColumn();
      if (rCol >= cIter && rCol <= cIter + numNewCols) return false;
      return true;
    });
    
    const futureColor = "#c9daf8"; 
    const joukinColor = "#fce5cd"; 
    const teikiColor  = "#d9d2e9"; 
    const senkouColor = "#d9ead3";
    
    targetLocs.forEach(loc => {
      tempRange.copyTo(targetSheet.getRange(baseRow + 2, cIter));
      targetSheet.getRange(baseRow + 2, cIter).setValue(loc).setFontWeight("bold");
      
      const allShifts = [];
      const writeDocs = (docArray, rowOffset, defaultColor) => {
        const uniqueDocs = [];
        const seen = new Set();
        docArray.forEach(d => {
          d.shifts.forEach(s => allShifts.push({ name: d.name, ...s }));
          if (!seen.has(d.name)) { seen.add(d.name); uniqueDocs.push(d); }
        });
        
        let cIdx = cIter + 1; 
        uniqueDocs.slice(0, 7).forEach(d => {
          const cell = targetSheet.getRange(baseRow + 2 + rowOffset, cIdx);
          cell.setValue(d.name);
          cell.setBackground(d.isFuture ? futureColor : defaultColor);
          
          const gridRange = targetSheet.getRange(baseRow + 8, cIter + 3, 70, 12);
          const bgCol = d.isFuture ? futureColor : defaultColor;
          cfRules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(d.name).setBackground(bgCol).setFontColor("#000000").setRanges([gridRange]).build());
          cIdx++;
        });
        return uniqueDocs.map(d => d.name);
      };
      
      const sNames = writeDocs(locDocs[loc].senkou, 1, senkouColor);
      const jNames = writeDocs(locDocs[loc].joukin, 2, joukinColor);
      const tNames = writeDocs(locDocs[loc].teiki, 3, teikiColor);

      // ★ 拠点メモへの自動追記
      let memoLines = ["拠点メモ"];
      if (locOpenDates[loc] && locOpenDates[loc] > snapDate) {
        let oStr = Utilities.formatDate(locOpenDates[loc], Session.getScriptTimeZone(), "yyyy/MM/dd");
        memoLines.push(`${oStr} 開院予定`);
      }
      
      const addMemo = (docArray, typeLabel) => {
        const seenMemo = new Set();
        docArray.forEach(d => {
          if (!seenMemo.has(d.name)) {
            seenMemo.add(d.name);
            
            // 新規入職者のメモ
            if (d.isFutureJoin) {
              let shiftGroups = {};
              d.shifts.forEach(s => {
                let timeStr = `${('0'+s.sH).slice(-2)}:00-${('0'+s.eH).slice(-2)}:00`;
                if (!shiftGroups[timeStr]) shiftGroups[timeStr] = [];
                if (!shiftGroups[timeStr].includes(s.dow)) shiftGroups[timeStr].push(s.dow);
              });
              let shiftStrs = [];
              const dowOrder = ["月", "火", "水", "木", "金", "土", "日"];
              for (let timeStr in shiftGroups) {
                let sortedDows = shiftGroups[timeStr].sort((a,b) => dowOrder.indexOf(a) - dowOrder.indexOf(b));
                shiftStrs.push(`${sortedDows.join("・")} ${timeStr}`);
              }
              let shiftText = shiftStrs.length > 0 ? `（${shiftStrs.join("、")}）` : "";
              memoLines.push(`${d.joinDateStr} ${d.name}医師 ${typeLabel}入職予定 ${shiftText}`);
            }
            
            // 既存医師のスライド（異動）メモ
            if (d.moveMemos && d.moveMemos.length > 0) {
              d.moveMemos.forEach(m => memoLines.push(m));
            }
          }
        });
      };
      addMemo(locDocs[loc].joukin, "常勤");
      addMemo(locDocs[loc].teiki, "非常勤");
      
      if (memoLines.length > 1) {
        targetSheet.getRange(baseRow + 2, cIter + 10).setValue(memoLines.join("\n"));
      }
      
      // プルダウン設定
      const allNames = ["募集", "休館日", "未開院", ...jNames, ...tNames, ...sNames].filter(Boolean);
      const rule = SpreadsheetApp.newDataValidation().requireValueInList(allNames, true).build();
      
      const gridRangeValues = targetSheet.getRange(baseRow + 8, cIter, 70, 3).getDisplayValues();
      const writeGrid = new Array(70).fill(null).map(() => new Array(12).fill(""));
      
      let currentDow = "", currentWeek = 1;
      for (let r = 0; r < 70; r++) {
        let rDow = String(gridRangeValues[r][0]).trim();
        let rWeek = String(gridRangeValues[r][1]).trim();
        let rShin = String(gridRangeValues[r][2]).trim();
        
        if (rDow) currentDow = rDow;
        if (rWeek) currentWeek = parseInt(rWeek, 10);
        
        if (rShin === "1診目") {
          let r1 = new Array(12).fill("");
          let r2 = new Array(12).fill("");
          let dailyShifts = allShifts.filter(s => s.dow === currentDow && s.weeks.includes(currentWeek));
          
          dailyShifts.forEach(shift => {
            for (let h = shift.sH; h < shift.eH; h++) {
              let idx = h - 9;
              if (idx >= 0 && idx < 12 && idx !== 4 && idx !== 5) {
                if (r1[idx] === shift.name || r2[idx] === shift.name) continue; 
                if (!r1[idx]) r1[idx] = shift.name;
                else if (!r2[idx]) r2[idx] = shift.name;
              }
            }
          });
          
          for (let c = 0; c < 12; c++) {
            if (c !== 4 && c !== 5 && !r1[c]) r1[c] = "募集";
          }
          writeGrid[r] = r1;
          writeGrid[r+1] = r2;
        }
      }
      
      targetSheet.getRange(baseRow + 8, cIter + 3, 70, 12).setValues(writeGrid).setDataValidation(rule);
      
      const cfRange = targetSheet.getRange(baseRow + 8, cIter + 3, 70, 12);
      cfRules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("募集").setBackground("#ffff00").setFontColor("#ff0000").setRanges([cfRange]).build());
      cfRules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("休館日").setBackground("#cccccc").setFontColor("#666666").setRanges([cfRange]).build());
      
      cIter += 16;
    });
    
    targetSheet.setConditionalFormatRules(cfRules);
    if (cIter > 1) targetSheet.setColumnWidths(1, cIter - 1, 76);
    
    const finalMaxRows = targetSheet.getMaxRows();
    if (finalMaxRows > 78) {
      targetSheet.deleteRows(79, finalMaxRows - 78);
    }
    
    targetSheet.setFrozenRows(8);
    
    return `${params.targetArea} エリアのボード生成が完了しました！`;
    
  } catch (error) {
    console.error("生成エラー: " + error.message);
    throw error;
  }
}