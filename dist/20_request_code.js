"use strict";
function show_requestform() {
    const template = HtmlService.createTemplateFromFile("20_request_form");
    template.namelist = get_namelist();
    const html = template.evaluate().setWidth(400).setHeight(600);
    if (!html) {
        dialog("05_sidebar.htmlが見つかりませんでした。");
        throw new Error('Sidebar HTML not found');
    }
    ;
    SpreadsheetApp.getUi().showModelessDialog(html, "シフト希望 入力フォーム");
}
;
function show_requestform_url() {
    const url = base_url()
        + "?page=" + encodeURIComponent("request_form")
        + "&token=" + encodeURIComponent(create_token("request_form"));
    const html = HtmlService.createHtmlOutput(`
        <div style="font-family:Arial,sans-serif;padding:16px;">
            <p>以下をクリックして開いてください：</p>
            <a href="${url}" target="_blank">${url}</a>
        </div>
    `)
        .setWidth(520)
        .setHeight(140);
    SpreadsheetApp.getUi().showModelessDialog(html, "シフト希望 入力フォーム用URL");
}
;
function get_requestform_data(name) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
        sheet = ss.insertSheet(name);
        ss.setActiveSheet(sheet);
        ss.moveActiveSheet(ss.getSheets().length);
        sheet.hideSheet();
        sheet.getRange("B2:F2").setValues([["日付", "開始時間", "終了時間", "最低時間", "最大時間"]]);
    }
    else if (sheet.getLastRow() === 0) {
        sheet.getRange("B2:F2").setValues([["日付", "開始時間", "終了時間", "最低時間", "最大時間"]]);
    }
    ;
    if (sheet.getLastRow() < 2) {
        return [];
    }
    ;
    const request_data = sheet.getRange("B2:F" + sheet.getLastRow()).getValues()
        .filter(row => row[0] instanceof Date && row[1] instanceof Date && row[2] instanceof Date);
    request_data.map(row => {
        if (row[0] instanceof Date) {
            row[0] = row[0].toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });
            row[1] = row[1].toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
            row[2] = row[2].toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
        }
    });
    return request_data;
}
;
function save_requestform_data(name, data) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
        sheet = ss.insertSheet(name);
        ss.setActiveSheet(sheet);
        ss.moveActiveSheet(ss.getSheets().length);
        sheet.hideSheet();
        sheet.getRange("B2:F2").setValues([["日付", "開始時間", "終了時間", "最低時間", "最大時間"]]);
    }
    else if (sheet.getLastRow() === 0) {
        sheet.getRange("B2:F2").setValues([["日付", "開始時間", "終了時間", "最低時間", "最大時間"]]);
    }
    ;
    data.forEach(data_row => {
        const sheet_values = sheet.getDataRange().getValues();
        for (let i = sheet_values.length - 1; i >= 0; i--) {
            console.log("data" + data_row[0], "sheet" + sheet_values[i][1]);
            if (data_row[0] === new Date(sheet_values[i][1]).toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' })) {
                sheet.deleteRow(i + 1);
            }
            ;
        }
        ;
    });
    data.forEach(data_row => {
        if (data_row[1] === "" || data_row[2] === "")
            return;
        sheet.appendRow(["", ...data_row]);
    });
    /*if (range_data.length > 0) {
        sheet.appendRow(range_data);
    };*/
    sheet_format(sheet, sheet.getLastRow() - 1, sheet.getLastColumn() - 1);
    const range = sheet.getRange(3, 1, sheet.getLastRow() - 2, sheet.getLastColumn());
    const values = range.getValues();
    values.sort((a, b) => {
        let a_date = new Date(a[1]).getTime();
        let b_date = new Date(b[1]).getTime();
        if (isNaN(a_date))
            a_date = 0;
        if (isNaN(b_date))
            b_date = 0;
        return b_date - a_date;
    });
    range.setValues(values);
}
;
