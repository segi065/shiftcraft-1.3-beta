function show_shiftform() {
    const template = HtmlService.createTemplateFromFile("10_shift_form");
        template.namelist = get_namelist();
    const html = template.evaluate().setWidth(400).setHeight(600);
    if (!html) {
        dialog("05_sidebar.htmlが見つかりませんでした。");
        throw new Error('Sidebar HTML not found');
    };
    SpreadsheetApp.getUi().showModelessDialog(html, "シフト調整 入力フォーム");
};

function show_shiftform_url() {
    const url = base_url() 
                    + "?page="  + encodeURIComponent("shift_form") 
                    + "&token=" + encodeURIComponent(create_token("shift_form"));

    const html = HtmlService.createHtmlOutput(`
        <div style="font-family:Arial,sans-serif;padding:16px;">
            <p>以下をクリックして開いてください：</p>
            <a href="${url}" target="_blank">${url}</a>
        </div>
    `)
    .setWidth(520)
    .setHeight(140);
    
    SpreadsheetApp.getUi().showModelessDialog(html, "シフト調整 入力フォーム用URL");
};

function get_shiftform_data(name: string) {
    const ss = getsheet("shift_data");

    const data= ss.getRange("B2:F"+ss.getLastRow()).getValues();
    const data_name = data.filter(row => row[0] === name);
    
    console.log(data_name);
    console.log(name);
    console.log(data);
    data_name.map(row => {        
        row[1] = row[1].toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });                
        row[2] = row[2].toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
        row[3] = row[3].toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
    });

    return data_name;
};

function save_shiftform_data(name: string, data: (string | number)[][]) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getsheet("shift_data");

    data.forEach(data_row => {

        const sheet_data = sheet.getDataRange().getValues();
        for(let i = sheet_data.length - 1; i >= 0; i--) {
            if (sheet_data[i][1] === name && new Date(sheet_data[i][2]).toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' }) === data_row[0]) {
                sheet.deleteRow(i + 1);
            };
        };
    });

    data.forEach(data_row => {
        if (data_row[1] === "" || data_row[2] === "") return;
        sheet.appendRow(["", name, ...data_row]);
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
        if (isNaN(a_date)) a_date = 0;
        if (isNaN(b_date)) b_date = 0;
        return b_date - a_date;
    });

    range.setValues(values);
};