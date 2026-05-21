// 【重要】スプレッドシートのIDを忘れずに設定してください
const SPREADSHEET_ID = '1AAgHHklBOoF-ybtgx4P2lIvB2WsrTa9IMfvGPzwTryk';
const DATA_SHEET_NAME = 'Data';
// 新しいt数データシートを定義
const TONNAGE_SHEET_NAME = 'TonnageData'; 
const TIME_ZONE = Session.getScriptTimeZone();

// 拠点ごとの庫番リストを定義 (変更なし)
const WAREHOUSE_CONFIG = {
  'CSC香椎': ['101号', '102号', '201号', '202号', '203号', '301号', '302号', '303号', '401号', '402号', '403号', '111号', '112号', '311号', '312号', '411号', '412号', '511号', '512号'],
  'CSC箱崎': ['111', '112', '113/114', '115', '116', '117','121', '122', '123', '221/222', '223', '224', '131', '132/133', '231', '232'],
  'CSC古賀': ['11号', '12号', '13号', '15号', '16号', '17号', '21号', '22号', '23号', '25号', '26号', '211号', '212号'],
  '九冷興産': ['100号','101号', '102号', '103号', '201/202', '203号', '24号']
};


// 庫番ごとの最大収容枚数データ（変更なし）
const CAPACITY_CONFIG = {
  '九冷興産': { '100号':{rack:0, floor:64,aisle:0},'101号': { rack: 60, floor: 495, aisle: 0 }, '102号': { rack: 85, floor: 450, aisle: 0 }, '103号': { rack: 240, floor: 347, aisle: 0 }, '201/202': { rack: 729, floor: 147, aisle: 0 }, '203号': { rack: 0, floor: 657, aisle: 0 }, '24号': { rack: 115, floor: 0, aisle: 0 } },
  'CSC箱崎': { '111': { rack: 0, floor: 0, aisle: 0 }, '112': { rack: 0, floor: 0, aisle: 0 }, '113/114': { rack: 0, floor: 0, aisle: 0 }, '115': { rack: 0, floor: 0, aisle: 0 }, '116': { rack: 0, floor: 0, aisle: 0 }, '117': { rack: 0, floor: 0, aisle: 0 }, '121': { rack: 0, floor: 340, aisle: 0 }, '122': { rack: 0, floor: 719, aisle: 0 }, '123': { rack: 192, floor: 90, aisle: 0 }, '221/222': { rack: 1008, floor: 72, aisle: 0 }, '223': { rack: 0, floor: 220, aisle: 0 }, '224': { rack: 0, floor: 561, aisle: 0 }, '131': { rack: 0, floor: 60, aisle: 0 }, '132/133': { rack: 0, floor: 1027, aisle: 0 }, '231': { rack: 0, floor: 522, aisle: 0 }, '232': { rack: 0, floor: 522, aisle: 0 } },
  'CSC香椎': { '101号': { rack: 0, floor: 342, aisle: 0 }, '102号': { rack: 0, floor: 330, aisle: 0 }, '201号': { rack: 384, floor: 336, aisle: 0 }, '202号': { rack: 384, floor: 336, aisle: 0 }, '203号': { rack: 0, floor: 210, aisle: 0 }, '301号': { rack: 384, floor: 336, aisle: 0 }, '302号': { rack: 384, floor: 336, aisle: 0 }, '303号': { rack: 0, floor: 210, aisle: 0 }, '401号': { rack: 1018, floor: 0, aisle: 0 }, '402号': { rack: 960, floor: 0, aisle: 0 }, '403号': { rack: 210, floor: 0, aisle: 0 }, '111号': { rack: 380, floor: 0, aisle: 0 }, '112号': { rack: 0, floor: 0, aisle: 0 }, '311号': { rack: 279, floor: 199, aisle: 0 }, '312号': { rack: 471, floor: 108, aisle: 0 }, '411号': { rack: 279, floor: 199, aisle: 0 }, '412号': { rack: 471, floor: 108, aisle: 0 }, '511号': { rack: 431, floor: 0, aisle: 0 }, '512号': { rack: 639, floor: 0, aisle: 0 } },
  'CSC古賀': { '11号': { rack: 0, floor: 425, aisle: 0 }, '12号': { rack: 0, floor: 552, aisle: 0 }, '13号': { rack: 0, floor: 384, aisle: 0 }, '15号': { rack: 240, floor: 189, aisle: 0 }, '16号': { rack: 0, floor: 126, aisle: 0 }, '17号': { rack: 0, floor: 28, aisle: 0 }, '21号': { rack: 0, floor: 608, aisle: 0 }, '22号': { rack: 0, floor: 760, aisle: 0 }, '23号': { rack: 0, floor: 608, aisle: 0 }, '25号': { rack: 648, floor: 38, aisle: 0 }, '26号': { rack: 0, floor: 168, aisle: 0 }, '211号': { rack: 1640, floor: 0, aisle: 0 }, '212号': { rack: 0, floor: 40, aisle: 0 } }
};

/**
 * Webアプリケーションとしてアクセスされたときに実行される関数
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('冷凍倉庫空き状況一括管理アプリ')
}
/**
 * HTMLに設定情報を渡す
 */
const ALL_WAREHOUSES = Object.keys(WAREHOUSE_CONFIG);

function getAppConfig(){
  //全体を先頭に追加したリストを作成
  const allWarehouseWithOverall=['全体', ...ALL_WAREHOUSES];
  return{
    warehouses:allWarehouseWithOverall,
    kubans: WAREHOUSE_CONFIG,
    capacity: CAPACITY_CONFIG
  };
}

/**
 * 【修正】庫番ごとの空き枚数データを記録する
 */
function recordMultipleData(formDataArray) {
  try {
    if (!formDataArray || formDataArray.length === 0) {
      return { status: 'error', message: '空き枚数の入力データがありません。' };
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(DATA_SHEET_NAME);
    const writeRows = [];
    const now = new Date(); 

    const rowsToUpdate = [];

    formDataArray.forEach(formData => {
      // 数値チェック（空き枚数）
      const rack = parseInt(formData.rack, 10);
      const floor = parseInt(formData.floor, 10);
      const aisle = parseInt(formData.aisle, 10);
      
      if (isNaN(rack) || isNaN(floor) || isNaN(aisle) || rack < 0 || floor < 0 || aisle < 0) {
        throw new Error(`庫番 ${formData.kuban} の空き枚数に不正な値が入力されています。0以上の半角数字を入力してください。`);
      }

      // スプレッドシートのデータ行 (7列に戻す)
      const row = [
        now,                             // A: タイムスタンプ
        new Date(formData.inputDate),    // B: 入力日付
        formData.warehouse,              // C: 拠点名
        formData.kuban,                  // D: 庫番
        rack,                            // E: ラック空き枚数
        floor,                           // F: 床置き空き枚数
        aisle                            // G: 通路置き枚数
      ];

      if (formData.rowIndex) {
        rowsToUpdate.push({ rowNumber: parseInt(formData.rowIndex, 10), data: row });
      } else {
        writeRows.push(row);
      }
    });
    
    // 既存の行を更新
    rowsToUpdate.forEach(update => {
        // DATAシートは7列になった
        sheet.getRange(update.rowNumber, 1, 1, 7).setValues([update.data]); 
    });
    
    // 新しい行を追加
    if (writeRows.length > 0) {
      // 新規行追加時は、列数を7列に指定して書き込む
      sheet.getRange(sheet.getLastRow() + 1, 1, writeRows.length, 7).setValues(writeRows);
    }
    
    const message = (rowsToUpdate.length > 0 ? `${rowsToUpdate.length}件を更新` : '') + 
                    (writeRows.length > 0 ? `${writeRows.length}件を新規登録` : '');

    return { status: 'success', message: `${message}しました。`, action: 'create_bulk' };

  } catch (error) {
    Logger.log(error);
    return { status: 'error', message: '空き枚数データの処理中にエラーが発生しました: ' + error.message };
  }
}

/**
 * 【新規】拠点ごとの入庫t数・出庫t数・在庫t数を記録する
 */
function recordWarehouseTonnage(formData) {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        // TonnageData シートを使用
        const sheet = ss.getSheetByName(TONNAGE_SHEET_NAME);
        const now = new Date(); 

        const inboundT = parseFloat(formData.inboundT) || 0;
        const outboundT = parseFloat(formData.outboundT) || 0;
        const stockT = parseFloat(formData.stockT) || 0;
        
        if (isNaN(inboundT) || isNaN(outboundT) || isNaN(stockT)) {
            throw new Error(`t数に不正な値が入力されています。半角数字を入力してください。`);
        }

        const row = [
            now,                             // A: タイムスタンプ
            new Date(formData.inputDate),    // B: 入力日付
            formData.warehouse,              // C: 拠点名
            inboundT,                        // D: 入庫t数
            outboundT,                       // E: 出庫t数
            stockT                           // F: 在庫t数
        ];
        
        // rowIndexがあれば更新、なければ新規追加
        if (formData.rowIndex) {
            sheet.getRange(parseInt(formData.rowIndex, 10), 1, 1, 6).setValues([row]);
            return { status: 'success', message: `${formData.warehouse} のt数データを更新しました。`, action: 'update_tonnage' };
        } else {
            sheet.getRange(sheet.getLastRow() + 1, 1, 1, 6).setValues([row]);
            return { status: 'success', message: `${formData.warehouse} のt数データを新規登録しました。`, action: 'create_tonnage' };
        }

    } catch (error) {
        Logger.log(error);
        return { status: 'error', message: 't数データの処理中にエラーが発生しました: ' + error.message };
    }
}

/**
 * 【修正・拡張】指定された日付・拠点の最新の空き状況とt数データを取得する
 */
function getLatestVacancyDataByWarehouse(inputDate, warehouseName) {
    const vacancyData = getLatestVacancyDataRaw(DATA_SHEET_NAME, inputDate, warehouseName);
    const tonnageData = getLatestTonnageDataRaw(TONNAGE_SHEET_NAME, inputDate, warehouseName);
    
    // 庫番リストを基に結果を整形
    const kubans = WAREHOUSE_CONFIG[warehouseName] || [];
    const results = [];
    
    kubans.forEach(kuban => {
        const capacity = CAPACITY_CONFIG[warehouseName][kuban] || {rack:0, floor:0, aisle:0};

        if (vacancyData[kuban]) {
            results.push({
                ...vacancyData[kuban].data,
                rowIndex: vacancyData[kuban].rowIndex,
                status: 'registered',
                capacity: capacity 
            });
        } else {
            // 未登録の庫番はキャパシティ情報のみで返す
            results.push({
                kuban: kuban,
                capacity: capacity,
                status: 'unregistered',
                rowIndex: null
            });
        }
    });
    
    return {
        vacancy: results,
        tonnage: tonnageData
    };
}

/**
 * 【ヘルパー】DATAシートから最新の空き状況を庫番ごとに取得
 */
function getLatestVacancyDataRaw(sheetName, inputDate, warehouseName) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    const allData = sheet.getDataRange().getValues();
    allData.shift(); // ヘッダー除去
    
    const TARGET_DATE_STRING = (inputDate || "").trim(); 
    const latestDataMap = {}; // Key: kuban

    allData.forEach((row, index) => {
        const rowDateString = Utilities.formatDate(row[1], TIME_ZONE, 'yyyy-MM-dd');
        
        // Dataシートは7列
        if (rowDateString === TARGET_DATE_STRING && row[2] === warehouseName) {
            const kuban = row[3];
            const timestamp = new Date(row[0]).getTime();
            const rowIndex = index + 2; 
            
            if (!latestDataMap[kuban] || timestamp > new Date(latestDataMap[kuban].data.timestamp).getTime()) {
                latestDataMap[kuban] = {
                    rowIndex: rowIndex,
                    data: {
                        timestamp: Utilities.formatDate(row[0], TIME_ZONE, 'yyyy/MM/dd HH:mm'), 
                        inputDate: rowDateString, 
                        warehouse: row[2],
                        kuban: row[3],
                        rack: row[4],
                        floor: row[5],
                        aisle: row[6],
                    }
                };
            }
        }
    });
    return latestDataMap;
}

/**
 * 【ヘルパー】TONNAGE_DATAシートから最新のt数データを取得
 */
function getLatestTonnageDataRaw(sheetName, inputDate, warehouseName) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    const allData = sheet.getDataRange().getValues();
    allData.shift(); // ヘッダー除去
    
    const TARGET_DATE_STRING = (inputDate || "").trim(); 
    const latestData = {
        inboundT: 0,
        outboundT: 0,
        stockT: 0,
        status: 'unregistered',
        rowIndex: null
    };

    allData.forEach((row, index) => {
        const rowDateString = Utilities.formatDate(row[1], TIME_ZONE, 'yyyy-MM-dd');
        
        // TonnageDataシートは6列
        if (rowDateString === TARGET_DATE_STRING && row[2] === warehouseName) {
            const timestamp = new Date(row[0]).getTime();
            const rowIndex = index + 2; 
            
            // 最新のデータのみを保持
            if (!latestData.rowIndex || timestamp > latestData.timestamp) {
                latestData.timestamp = timestamp;
                latestData.rowIndex = rowIndex;
                latestData.inboundT = row[3] || 0;
                latestData.outboundT = row[4] || 0;
                latestData.stockT = row[5] || 0;
                latestData.status = 'registered';
            }
        }
    });
    return latestData;
}

/**
 * 【修正】データ一覧表示用の関数（管理者向け）
 * 拠点と日付で集約し、最新の行を表示する。
 * 空き枚数（庫番数）から、空き枚数（通路以外）の合計に変更。
 */
function getAllDataForAdmin() {
    const vacancyData = getAllDataRaw(DATA_SHEET_NAME);
    const tonnageData = getAllDataRaw(TONNAGE_SHEET_NAME);

    // 1. 空き状況データの最新行を拠点x日付x庫番で抽出
    const latestVacancyByKuban = {}; // Key: 拠点_日付_庫番
    vacancyData.forEach((row, index) => {
        const rowDateString = Utilities.formatDate(row[1], TIME_ZONE, 'yyyy/MM/dd'); 
        const key = row[2] + '_' + rowDateString + '_' + row[3]; // 拠点_日付_庫番
        const timestamp = new Date(row[0]).getTime();
        
        // 【重要】ラック空き枚数(E列) + 床置き空き枚数(F列) の合計を計算
        const rack = row[4] || 0;
        const floor = row[5] || 0;
        const nonAisleVacancy = rack + floor; 
        
        if (!latestVacancyByKuban[key] || timestamp > latestVacancyByKuban[key].timestamp) {
            latestVacancyByKuban[key] = {
                timestamp: timestamp,
                rowIndex: index + 2,
                inputDate: rowDateString,
                warehouse: row[2],
                kuban: row[3],
                rack: rack,
                floor: floor,
                aisle: row[6],
                nonAisleVacancy: nonAisleVacancy,
                timestampString: Utilities.formatDate(row[0], TIME_ZONE, 'yyyy/MM/dd HH:mm')
            };
        }
    });
    
    // 2. t数データの最新行を拠点x日付で抽出
    const latestTonnageByWarehouse = {}; // Key: 拠点_日付
    tonnageData.forEach((row, index) => {
        const rowDateString = Utilities.formatDate(row[1], TIME_ZONE, 'yyyy/MM/dd'); 
        const key = row[2] + '_' + rowDateString; // 拠点_日付
        const timestamp = new Date(row[0]).getTime();
        
        if (!latestTonnageByWarehouse[key] || timestamp > latestTonnageByWarehouse[key].timestamp) {
            latestTonnageByWarehouse[key] = {
                timestamp: timestamp,
                rowIndex: index + 2,
                inputDate: rowDateString,
                warehouse: row[2],
                inboundT: row[3],
                outboundT: row[4],
                stockT: row[5],
                timestampString: Utilities.formatDate(row[0], TIME_ZONE, 'yyyy/MM/dd HH:mm')
            };
        }
    });
    
    // 3. 拠点と日付で集約
    const aggregatedData = {}; // Key: 拠点_日付
    
    // 空き状況データを集約
    Object.values(latestVacancyByKuban).forEach(item => {
        const key = item.warehouse + '_' + item.inputDate;
        
        // 関連するt数データを取得
        const tonnageItem = latestTonnageByWarehouse[key] || { 
            inboundT: 0, outboundT: 0, stockT: 0, status: 'unregistered', rowIndex: null, 
            timestamp: 0, timestampString: 'N/A' // タイムスタンプの初期値を設定
        };

        if (!aggregatedData[key]) {
            aggregatedData[key] = {
                warehouse: item.warehouse,
                inputDate: item.inputDate,
                nonAisleVacancyTotal: 0, 
                tonnage: tonnageItem,
                latestTimestamp: Math.max(item.timestamp, tonnageItem.timestamp),
                latestTimestampString: item.timestamp > tonnageItem.timestamp ? item.timestampString : tonnageItem.timestampString
            };
        }
        
        aggregatedData[key].nonAisleVacancyTotal += item.nonAisleVacancy; 
        
        // 最終更新日時を空き状況とt数の中で最も新しいものに更新
        if (tonnageItem.timestamp > aggregatedData[key].latestTimestamp) {
             aggregatedData[key].latestTimestamp = tonnageItem.timestamp;
             aggregatedData[key].latestTimestampString = tonnageItem.timestampString;
        } else if (item.timestamp > aggregatedData[key].latestTimestamp) {
             aggregatedData[key].latestTimestamp = item.timestamp;
             aggregatedData[key].latestTimestampString = item.timestampString;
        }
    });

    // t数データのみの行も追加（空き状況の入力がない場合）
    Object.values(latestTonnageByWarehouse).forEach(item => {
        const key = item.warehouse + '_' + item.inputDate;
        if (!aggregatedData[key]) {
            aggregatedData[key] = {
                warehouse: item.warehouse,
                inputDate: item.inputDate,
                nonAisleVacancyTotal: 0, // 空き枚数がない場合は 0
                tonnage: item,
                // 【修正】t数データitemのタイムスタンプを使用
                latestTimestamp: item.timestamp,
                latestTimestampString: item.timestampString
            };
        }
    });

    const results = Object.values(aggregatedData);
    // 最新のものが上に来るようにタイムスタンプでソート
    results.sort((a, b) => b.latestTimestamp - a.latestTimestamp);

    return results;
}

/**
 * 【ヘルパー】スプレッドシートの全生データを取得する
 */
function getAllDataRaw(sheetName) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    
    if (lastRow <= 1) return []; 
    
    // ヘッダー行を除いた全データを取得
    return sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
}

/**
 * 【修正・拡張】指定された行のデータをスプレッドシートから削除する
 * 拠点_日付ごとの全空き状況データとt数データを削除する
 */
function deleteData(warehouse, inputDate) {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        const vacancySheet = ss.getSheetByName(DATA_SHEET_NAME);
        const tonnageSheet = ss.getSheetByName(TONNAGE_SHEET_NAME);
        
        const deleteTargetDateString = inputDate.replace(/-/g, '/'); // 'YYYY/MM/DD'

        // 1. 空き状況データ (Dataシート) から該当データを特定し削除
        const vacancyData = getAllDataRaw(DATA_SHEET_NAME);
        const vacancyRowsToDelete = [];
        vacancyData.forEach((row, index) => {
            const rowDateString = Utilities.formatDate(row[1], TIME_ZONE, 'yyyy/MM/dd');
            if (row[2] === warehouse && rowDateString === deleteTargetDateString) {
                vacancyRowsToDelete.push(index + 2); // スプレッドシートの行番号
            }
        });
        
        // 行番号が大きい順に削除することで、インデックスのズレを防ぐ
        vacancyRowsToDelete.sort((a, b) => b - a);
        vacancyRowsToDelete.forEach(rowNum => vacancySheet.deleteRow(rowNum));

        // 2. t数データ (TonnageDataシート) から該当データを特定し削除
        const tonnageData = getAllDataRaw(TONNAGE_SHEET_NAME);
        const tonnageRowsToDelete = [];
        tonnageData.forEach((row, index) => {
            const rowDateString = Utilities.formatDate(row[1], TIME_ZONE, 'yyyy/MM/dd');
            if (row[2] === warehouse && rowDateString === deleteTargetDateString) {
                tonnageRowsToDelete.push(index + 2); // スプレッドシートの行番号
            }
        });
        
        tonnageRowsToDelete.sort((a, b) => b - a);
        tonnageRowsToDelete.forEach(rowNum => tonnageSheet.deleteRow(rowNum));

        return { status: 'success', message: `${warehouse} の ${inputDate} の入力データを全て削除しました (${vacancyRowsToDelete.length + tonnageRowsToDelete.length}件)。` };

    } catch (error) {
        Logger.log(error);
        return { status: 'error', message: 'データの削除中にエラーが発生しました: ' + error.message };
    }
}
/**
 * 【修正】ダッシュボード用の空き状況データを取得する（通路以外ベース）
 * 空き枚数: ラック + 床置き
 * 利用率: (総収容枚数 - 空き枚数) / 総収容枚数
 */
function getVacancyDashboardData(inputDate, warehouseName) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const dataSheet = ss.getSheetByName(DATA_SHEET_NAME);
    const tonnageSheet = ss.getSheetByName(TONNAGE_SHEET_NAME);
    const allData = dataSheet.getDataRange().getValues();
    allData.shift(); // ヘッダー除去
    
    const TARGET_DATE=new Date(inputDate);
    const TARGET_DATE_STRING = Utilities.formatDate(TARGET_DATE, TIME_ZONE, 'yyyy/MM/dd');
    //[追加：累計計算のための準備]
    //選択日付の月初を計算
    const firstDayOfMonth=new Date(TARGET_DATE.getFullYear(),TARGET_DATE.getMonth(),1);

    //[追加：累計ｔ数を取得]
    const cumulativeTonnage=getMonthlyCumulativeTonnage(TONNAGE_SHEET_NAME,firstDayOfMonth,TARGET_DATE,warehouseName);

    const filteredData = {}; // Key: 拠点_庫番

    // 1. DATAシートから該当日の最新データを拠点_庫番ごとに抽出
    allData.forEach((row) => {
        const rowDateString = Utilities.formatDate(row[1], TIME_ZONE, 'yyyy/MM/dd');
        
        if (rowDateString === TARGET_DATE_STRING) {
            const warehouse = row[2];
            const kuban = row[3];
            const key = warehouse + '_' + kuban;
            const timestamp = new Date(row[0]).getTime();
            
            // 拠点フィルタリング
            if (warehouseName === '全体' || warehouse === warehouseName) {
                if (!filteredData[key] || timestamp > new Date(filteredData[key].timestamp).getTime()) {
                    filteredData[key] = {
                        timestamp: row[0],
                        warehouse: warehouse,
                        kuban: kuban,
                        rack: row[4] || 0,
                        floor: row[5] || 0,
                        aisleStock: row[6] || 0,
                    };
                }
            }
        }
    });
    
    // 2. TonnageDataシートから該当日の最新データを拠点ごとに抽出 (変更なし)
    const tonnageData = {}; // Key: 拠点
    const allTonnage = tonnageSheet.getDataRange().getValues();
    allTonnage.shift();
    
    allTonnage.forEach((row) => {
        const rowDateString = Utilities.formatDate(row[1], TIME_ZONE, 'yyyy/MM/dd');
        
        if (rowDateString === TARGET_DATE_STRING) {
             const warehouse = row[2];
             const key = warehouse;
             const timestamp = new Date(row[0]).getTime();
            
            if (warehouseName === '全体' || warehouse === warehouseName) {
                if (!tonnageData[key] || timestamp > new Date(tonnageData[key].timestamp).getTime()) {
                    tonnageData[key] = {
                        timestamp: row[0],
                        warehouse: warehouse,
                        inboundT: row[3] || 0,
                        outboundT: row[4] || 0,
                        stockT: row[5] || 0
                    };
                }
            }
        }
    });

    // 3. データ集計 (通路以外ベースに修正)
    const summary = {}; // Key: 拠点
    let overallSummary = {
        totalKubans: 0,
        totalNonAisleVacancy: 0,
        totalNonAisleCapacity: 0,
        totalAisleStock:0,
        totalInboundT: cumulativeTonnage.overallInboundT,
        totalOutboundT: cumulativeTonnage.overallOutboundT,
        totalStockT: 0
    };

    // 拠点ごとの空き枚数を集計
    Object.values(filteredData).forEach(item => {
        const warehouse = item.warehouse;
        const kuban = item.kuban;
        const capacity = CAPACITY_CONFIG[warehouse][kuban];
        
        if (!capacity) return; 

        // 【修正】通路以外の空き枚数 (ラック + 床)
        const nonAisleVacancy = item.rack + item.floor; 
        // 【修正】通路以外の総収容枚数 (ラック + 床)
        const nonAisleMaxCapacity = (capacity.rack || 0) + (capacity.floor || 0);

        if (nonAisleMaxCapacity === 0) return; // 通路以外に収容能力がない庫番は集計対象外

        if (!summary[warehouse]) {
           //tonnageDate(日次データ)から、在庫ｔ数を初期値として設定
           const dayTonnage=tonnageData[warehouse]||{inboundT:0,outboundT:0,stockT:0};
           const monthlyTonnage=cumulativeTonnage[warehouse] || {inboundT:0,outboundT:0};

            summary[warehouse] = {
                warehouse: warehouse,
                totalNonAisleVacancy: 0,
                totalNonAisleCapacity: 0,
                totalAisleStock:0,
                kubanCount: 0,
                tonnage:{
                  stockT:dayTonnage.stockT,//当日在庫
                  inboundT:monthlyTonnage.inboundT,//累計入庫
                  outboundT:monthlyTonnage.outboundT //累計出庫
                }
            };
        }
        
        summary[warehouse].totalNonAisleVacancy += nonAisleVacancy;
        summary[warehouse].totalNonAisleCapacity += nonAisleMaxCapacity;
        summary[warehouse].totalAisleStock += item.aisleStock;
        summary[warehouse].kubanCount += 1;
        
        overallSummary.totalNonAisleVacancy += nonAisleVacancy;
        overallSummary.totalNonAisleCapacity += nonAisleMaxCapacity;
        overallSummary.totalAisleStock += item.aisleStock;
        overallSummary.totalKubans += 1;
    });
    
    // 拠点ごとのt数を集計に結合し、全体t数を計算
    Object.values(tonnageData).forEach(tItem => {
         const warehouse = tItem.warehouse;
         if (!summary[warehouse]) {
             // 空き枚数の入力がないがt数の入力がある場合
             const dayTonnage=tonnageData[warehouse] || {inboundT:0,outboundT:0,stockT:0};
             const monthlyTonnage=cumulativeTonnage[warehouse] || {inboundT:0,outboundT:0};

             summary[warehouse] = {
                warehouse: warehouse,
                totalNonAisleVacancy: 0,
                totalNonAisleCapacity: 0,
                totalAisleStock:0,
                kubanCount: 0,
                tonnage: {
                  stockT:tItem.stockT,//当日在庫
                  inboundT:monthlyTonnage.inboundT,//累計入庫
                  outboundT:monthlyTonnage.outboundT //累計出庫
                }
            };
         } else {
             // 空き枚数の入力があり、t数のデータが初期値だった場合、t数データを上書き
             summary[warehouse].tonnage.stockT = tItem.stockT;
         }
         
         //overallSummary.totalInboundT += tItem.inboundT;
         //verallSummary.totalOutboundT += tItem.outboundT;
         overallSummary.totalStockT += tItem.stockT;
    });


    // 4. 結果の整形
    const results = Object.values(summary).map(s => {
        const capacity = s.totalNonAisleCapacity;
        const vacancy = s.totalNonAisleVacancy;
        const aisleStock=s.totalAisleStock;
        
        let utilizationRate = 0;
        if (capacity > 0) {
          //const effectiveVacancy=Math.max(0,vacancy-aisleStock);
          const effectiveVacancy=vacancy-aisleStock;

            // 空き率 = 100 * (1 - （(空き-通路置き） / 総容量))
            utilizationRate = 100 * (effectiveVacancy/capacity);
        }
        
        return {
            warehouse: s.warehouse,
            totalNonAisleVacancy: vacancy,
            totalNonAisleCapacity: capacity,
            totalAisleStock:aisleStock,
            kubanCount: s.kubanCount,
            tonnage: s.tonnage,
            utilizationRate: utilizationRate.toFixed(1) // 小数点1桁まで
        };
    });
    
    // 全体集計の計算
    const overallCapacity = overallSummary.totalNonAisleCapacity;
    const overallVacancy = overallSummary.totalNonAisleVacancy;
    const overallAisleStock=overallSummary.totalAisleStock;
    let overallUtilizationRate = 0;

    if (overallCapacity > 0) {
      // const effectiveVacancy=Math.max(0,overallVacancy-overallAisleStock);
      const effectiveVacancy=overallVacancy-overallAisleStock;
        overallUtilizationRate = 100 * (effectiveVacancy / overallCapacity);
    }
    overallSummary.utilizationRate = overallUtilizationRate.toFixed(1);
    //overallSummary.totalNonAisleCapacity = overallCapacity;
    overallSummary.warehouse = '全体';

    return {
        summaries: results,
        overall: overallSummary
    };

/**
 * 【新規関数】指定された期間と拠点に対する月間累計t数データを計算
 * @param {string} sheetName - TonnageDataシート名
 * @param {Date} startDate - 月初の日付 (検索開始日)
 * @param {Date} endDate - 選択された日付 (検索終了日)
 * @param {string} warehouseName - 拠点名 ('全体'または具体的な拠点名)
 * @returns {object} 累計入庫t数 (inboundT) と累計出庫t数 (outboundT) を含むオブジェクト
 */
function getMonthlyCumulativeTonnage(sheetName, startDate, endDate, warehouseName) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    const allData = sheet.getDataRange().getValues();
    allData.shift(); // ヘッダー除去

    const cumulativeTonnageByWarehouse={};
      let overallInboundT = 0;
      let overallOutboundT = 0;

    // 期間内の最新データを拠点・日付ごとに抽出
    const dailyTonnageMap = {}; // Key: 拠点名_yyyy/MM/dd
    
    allData.forEach((row) => {
        const rowDate = new Date(row[1]); // B列: 入力日付
        const rowDateString = Utilities.formatDate(rowDate, TIME_ZONE, 'yyyy/MM/dd');
        const warehouse = row[2];
        const timestamp = new Date(row[0]).getTime(); // A列: タイムスタンプ
        const key = warehouse + '_' + rowDateString;

        // 検索期間内のデータかチェック (月末の日付までを範囲に含む)
        if (rowDate >= startDate && rowDate <= endDate) {
            // 拠点フィルタリング
            if (warehouseName === '全体' || warehouse === warehouseName) {
                // その日、その拠点の最新のデータのみを保持
                if (!dailyTonnageMap[key] || timestamp > dailyTonnageMap[key].timestamp) {
                    dailyTonnageMap[key] = {
                       warehouse:warehouse,
                       timestamp: timestamp,
                        // row[3]: 入庫t数, row[4]: 出庫t数
                        inboundT: parseFloat(row[3]) || 0, 
                        outboundT: parseFloat(row[4]) || 0,
                    };
                }
            }
        }
    });

    // 最新のデータを集計
    Object.values(dailyTonnageMap).forEach(item => {
       const warehouse=item.warehouse;
       
       if(!cumulativeTonnageByWarehouse[warehouse]){
          cumulativeTonnageByWarehouse[warehouse]={
            inboundT:0,
            outboundT:0

          }
       }
        cumulativeTonnageByWarehouse[warehouse].inboundT += item.inboundT;
        cumulativeTonnageByWarehouse[warehouse].outboundT += item.outboundT;

        overallInboundT +=item.inboundT;
        overallOutboundT +=item.outboundT;
    });

    return {
        // overallInboundT の代わりに inboundT / outboundT に修正（getVacancyDashboardData側と合わせるため）
        ...cumulativeTonnageByWarehouse,
        overallInboundT: overallInboundT,
        overallOutboundT: overallOutboundT,
    };
}

}
