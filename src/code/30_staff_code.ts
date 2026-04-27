function show_staffform() {
    const template = HtmlService.createTemplateFromFile("30_staff_form");
        template.namelist = get_namelist();
    const html = template.evaluate().setWidth(400).setHeight(600);
    if (!html) {
        dialog("30_staff.htmlが見つかりませんでした。");
        throw new Error('Sidebar HTML not found');
    };
    SpreadsheetApp.getUi().showModelessDialog(html, "スタッフ 入力フォーム");
};

function entry_staff(name: string) {
    const sheet = getsheet('staff');
    const row = sheet.getLastRow() + 1;
    
    sheet.getRange(row, 2).setValue(name);    
};

function delete_staff(name: string) {
    const sheet = getsheet('staff');
    const search = sheet.getRange('B1:B' + sheet.getLastRow()).getValues().map(row => row[0]).indexOf(name);

    sheet.deleteRow(search + 1);
};
/*function onEdit(e: GoogleAppsScript.Events.SheetsOnEdit) {
    const sheet = e.source.getActiveSheet();
    if (sheet.getName() !== SHEET_NAMES.staff) return;

    const staff_names = sheet.getRange("B3:B" + sheet.getLastRow()).getValues().map(row => row[0]);

    const staff_data = [];
    staff_data.push(["名前", "URL"]);

    staff_names.forEach(name => {
        const token = create_token(name);
        const url = base_url() + "?name=" + encodeURIComponent(name) + "&token=" + encodeURIComponent(token);
        staff_data.push([name, url]);
    });

    sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setValues(staff_data);
        sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setFontSize(12);
        sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setBorder(true, true, true, true, true, true);
        sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setHorizontalAlignment("center");
        sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setVerticalAlignment("middle");
        sheet.getRange(2, 2, 1, staff_data[0].length).setBackground("#e3f2fd");

};*/

function staff_url() {
    const sheet = getsheet('staff');
    const staff_names = sheet.getRange("B3:B" + sheet.getLastRow()).getValues().map(row => row[0]);

    const staff_data = [];
    staff_data.push(["名前", "URL"]);

    staff_names.forEach(name => {
        const token = create_token(name);
        const url = base_url() + "?name=" + encodeURIComponent(name) + "&token=" + encodeURIComponent(token);
        staff_data.push([name, url]);
    });

    sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setValues(staff_data);
        sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setFontSize(12);
        sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setBorder(true, true, true, true, true, true);
        sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setHorizontalAlignment("center");
        sheet.getRange(2, 2, staff_data.length, staff_data[0].length).setVerticalAlignment("middle");
        sheet.getRange(2, 2, 1, staff_data[0].length).setBackground("#e3f2fd");
};

function show_requestform_url() {
    const url = base_url() 
                    + "?page="  + encodeURIComponent("staff_form") 
                    + "&token=" + encodeURIComponent(create_token("staff_form"));

    const html = HtmlService.createHtmlOutput(`
        <div style="font-family:Arial,sans-serif;padding:16px;">
            <p>以下をクリックして開いてください：</p>
            <a href="${url}" target="_blank">${url}</a>
        </div>
    `)
    .setWidth(520)
    .setHeight(140);
    
    SpreadsheetApp.getUi().showModelessDialog(html, "新規スタッフ用URL");
};