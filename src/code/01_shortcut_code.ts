const ss = SpreadsheetApp.getActiveSpreadsheet();
const SHEET_NAMES = {
    shift_staff: 'シフト調整_スタッフ別',
    shift_time: 'シフト調整_タイムテーブル型',
    shift_day: 'シフト調整_日間',
    shift_data: 'シフト_データベース',

    request_staff: 'シフト希望_スタッフ別',
    request_time: 'シフト希望_タイムテーブル型',
    
    staff: 'スタッフ',
    shiftneeds: 'シフト必要数',

    error_log: 'エラーログ',
};


function getsheet(key:keyof typeof SHEET_NAMES) {
    let sheet = ss.getSheetByName(SHEET_NAMES[key]);
    if (!sheet){
        
        dialog(`シート「${SHEET_NAMES[key]}」${key}が見つかりませんでした。`);
        sheet = ss.insertSheet(SHEET_NAMES[key]);
    }
    return sheet;
};


function getdates() {
    const needs_data = getsheet('shiftneeds').getRange("B2:I"+getsheet('shiftneeds').getLastRow()).getValues();
    const dates = needs_data[0].slice(1).map((d: any) => Utilities.formatDate(new Date(d), "Asia/Tokyo", "yyyy-MM-dd"));
    if (!dates) {
        dialog("日付データが見つかりませんでした。");
        throw new Error('No date data found');
    }

    return dates;
};

function get_namelist() {
    const names = getsheet('staff').getRange("B3:B"+getsheet('staff').getLastRow()).getValues();
    if (!names) {
        dialog("スタッフシートに名前が見つかりませんでした。");
        throw new Error('No staff names found');
    };
    return names.map(row => row[0]);
};

function sheet_format(sheet: GoogleAppsScript.Spreadsheet.Sheet, row: number, col: number) {
    sheet.getRange(2, 2, row, col).setFontSize(12);
    sheet.getRange(2, 2, row, col).setBorder(true, true, true, true, true, true);
    sheet.getRange(2, 2, row, col).setHorizontalAlignment("center");
    sheet.getRange(2, 2, row, col).setVerticalAlignment("middle");
    sheet.getRange(2, 2, 1, col).setBackground("#e3f2fd");
    sheet.getRange(2, 2, row, 1).setBackground("#f1f8e9");
};


function include(filename: string, sheet?: string) {
    const template = HtmlService.createTemplateFromFile(filename);
    template.sheetname = sheet ?? null;

    return template.evaluate().getContent();
};