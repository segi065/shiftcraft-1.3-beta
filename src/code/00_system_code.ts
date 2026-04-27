function setproperties() {
    const url = "https://script.google.com/macros/s/AKfycbwH4KuqSkKiE0gHzq6XevoSiWm2XYTyM_EwgFASHlBejoYnqSyr18tbjBqueMJCmpeuaQ/exec";
    PropertiesService.getScriptProperties().setProperty("WEB_APP_URL", url);
};

function base_url() {
    const url = PropertiesService.getScriptProperties().getProperty("WEB_APP_URL");
    if (!url) {
        dialog("WebアプリのURLが設定されていません。管理者に連絡してください。");
        throw new Error("Web app URL not set");
    };
    return url;
};

function onOpen() {
    const ui = SpreadsheetApp.getUi();

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if(Object.values(SHEET_NAMES).some(name => !ss.getSheetByName(name))){
        const insert_sheet: string[] = [];
        Object.entries(SHEET_NAMES).forEach(([key, name])=> {
            let sheet = ss.getSheetByName(name);
            if (!sheet) {
                sheet = ss.insertSheet(name);
                insert_sheet.push(name);
            };
            if (key === "staff"){
                const template = HtmlService.createTemplateFromFile("20_request_form");
                    template.namelist = get_namelist();
                const html = template.evaluate().setWidth(400).setHeight(600);
                if (!html) {
                    dialog("05_sidebar.htmlが見つかりませんでした。");
                    throw new Error('Sidebar HTML not found');
                };
                SpreadsheetApp.getUi().showModelessDialog(html, "シフト希望 入力フォーム");
                
            }
        });
        dialog(`${insert_sheet.join(",")} のシートを追加しました。`);
    }
    ui.createMenu("カスタムメニュー")
        .addSubMenu(ui.createMenu("シフト調整")
            .addItem("シフト調整 スタッフ別", "shift_staff_modal")
            .addItem("シフト調整 タイムテーブル型", "shift_time_modal")
            .addItem("シフト調整 日間", "shift_day_modal")
            .addItem("シフト調整 日間 セーブ", "shift_day_save")
        )
        
        .addSubMenu(ui.createMenu("シフト希望")
            .addItem("シフト希望 スタッフ別"  , "request_staff_modal")
            .addItem("シフト希望 タイムテーブル型", "request_time_modal")
        )
        .addSubMenu(ui.createMenu("入力フォーム")
            .addItem("シフト調整 入力フォーム", "show_shiftform")
            .addItem("シフト希望 入力フォーム", "show_requestform")
            .addItem("スタッフ新規登録", "show_staffform")
        )
        .addSubMenu(ui.createMenu("URL表示")
            .addItem("シフト調整 入力フォームのURL表示", "show_shiftform_url")
            .addItem("シフト希望 入力フォームのURL表示", "show_requestform_url")
            .addItem("スタッフ新規登録のURL表示", "show_staffform_url")
        )
        .addToUi();

    if(getsheet('error_log').getRange("A1").getValue()) {
        move_sheet('error_log');
    };
};

function move_sheet(key:keyof typeof SHEET_NAMES) {
    const sheet = getsheet(key);
    ss.setActiveSheet(sheet);
};

/*function move_day1() {
    move_sheet('shiftcraft_day');
    shiftcraft_oneday(getdates()[0]);
};
function move_day2() {
    move_sheet('shiftcraft_day');
    shiftcraft_oneday(getdates()[1]);
}
function move_day3() {
    move_sheet('shiftcraft_day');
    shiftcraft_oneday(getdates()[2]);
};
function move_day4() {
    move_sheet('shiftcraft_day');
    shiftcraft_oneday(getdates()[3]);
};
function move_day5() {
    move_sheet('shiftcraft_day');
    shiftcraft_oneday(getdates()[4]);
};
function move_day6() {
    move_sheet('shiftcraft_day');
    shiftcraft_oneday(getdates()[5]);
};
function move_day7() {
    move_sheet('shiftcraft_day');
    shiftcraft_oneday(getdates()[6]);
};*/

/*function move_time() {
    move_sheet('shiftcraft_time');
};

function move_person() {
    move_sheet('shiftcraft_staff');
}*/