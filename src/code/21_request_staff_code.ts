function request_staff_modal() {
    const template = HtmlService.createTemplateFromFile('21_request_staff');
    const html = template.evaluate().setWidth(300).setHeight(400);
    SpreadsheetApp.getUi().showModalDialog(html, 'シフト希望_スタッフ別');
};

function request_staff_generate(week: string) {

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staff = get_namelist();

    const week_match:any = week.match(/(\d{4})年\s*(\d{2})\/(\d{2})\s*~\s*(\d{2})\/(\d{2})/);
        if(!week_match) {
            throw new Error("日付の形式が正しくありません");
        };

    const start_date = new Date(week_match[1], week_match[2] - 1, week_match[3]);
    const end_date = new Date(week_match[1], week_match[4] - 1, week_match[5]);

    const dates: string[] = [];
    for(let d = start_date; d <= end_date; d.setDate(d.getDate() + 1)) {
        dates.push(d.toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' }));
    };

    const sheet_write: string[][] = [];
    sheet_write.push(["名前", ...dates , "最低時間", "最大時間"]);

    staff.forEach((name) => {
        
        const sheet_write_row: string[] = [name];
        const sheet = ss.getSheetByName(name);
        if(!sheet || sheet.getLastRow() === 0) {
            sheet_write_row.push("", "", "", "", "", "", "", "", "");
            sheet_write.push(sheet_write_row);
            return;
        };

        const data: (Date | string | number)[][] = sheet.getRange("B2:F"+sheet.getLastRow()).getValues();

        data.shift();
        data.map(row => {
            if(row[0] instanceof Date && row[1] instanceof Date && row[2] instanceof Date) {
                row[0] = row[0].toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });
                row[1] = row[1].toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
                row[2] = row[2].toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
            }
        });

        let min = "";
        let max = "";

        dates.forEach(date => {
            const data_filter = data.filter(row => row[0] === date);
            const sheet_write_cell: string[] = [];
            data_filter.forEach(row => {
                const start = row[1];
                const end = row[2];
                sheet_write_cell.push(`${start}-${end}`);
            });
            sheet_write_row.push(sheet_write_cell.join("\n"));

            if(data_filter.length > 0) {
                min = data_filter[0][3].toString();
                max = data_filter[0][4].toString();                
            };
        });

        sheet_write_row.push(min);
        sheet_write_row.push(max);        

        sheet_write.push(sheet_write_row);
    });

    const table_ss = getsheet('request_staff');
    table_ss.clear();
    table_ss.getRange(2, 2, sheet_write.length, sheet_write[0].length).setValues(sheet_write);
    sheet_format(table_ss, sheet_write.length, sheet_write[0].length);
    table_ss.getRange(2, 10, sheet_write.length, 2).setBackground("#f1f8e9");

    move_sheet('request_staff');
};
/*    const data = getsheet('shiftrequest_form').getRange("B2:E"+getsheet('shiftrequest_form').getLastRow()).getValues();
    const range_data = getsheet('shiftrequest_form_range').getRange("B2:D"+getsheet('shiftrequest_form_range').getLastRow()).getValues();
    const table_ss = getsheet('shiftrequest_staff');
    const needs_data = getsheet('shiftneeds').getRange("B2:I"+getsheet('shiftneeds').getLastRow()).getValues();
    const staff_data = getsheet('staff').getRange("B2:C"+getsheet('staff').getLastRow()).getValues();
    
    data.shift();
    data.forEach(row => {
        row[1] = Utilities.formatDate(row[1], "Asia/Tokyo", "yyyy/MM/dd");
    });

    const names = staff_data.slice(1).map(row => row[0]);o", "yyyy/MM/dd"));

    const output: any[][] = [];
    output.push(["名前", ...dates, "最低時間", "最大時間"]);

    names.forEach(name => {
        const row = [name];
        dates.forEach(date => {
            const request = data
                .filter(row => row[0] === name && row[1] === date)
                .map(row => `${Utilities.formatDate(row[2], "Asia/Tokyo", "HH:mm")}-${Utilities.formatDate(row[3], "Asia/Tokyo", "HH:mm")}`);

            row.push(request.join("\n"));
        });

        const range = range_data.find(r => r[0] === name);
        if (range) {
            row.push([range[1]]);
            row.push([range[2]]);
        } else {
            row.push([""]);
            row.push([""]);
        }

        output.push(row);
        
    });
    
    table_ss.clear();
    table_ss.getRange(2, 2, output.length, output[0].length).setValues(output);
        table_ss.getRange(2, 2, output.length, output[0].length).setFontSize(12);
        table_ss.getRange(2, 2, output.length, output[0].length).setBorder(true, true, true, true, true, true);
        table_ss.getRange(2, 2, output.length, output[0].length).setHorizontalAlignment("center");
        table_ss.getRange(2, 2, output.length, output[0].length).setVerticalAlignment("middle");
        table_ss.getRange(2, 2, 1, output[0].length).setBackground("#e3f2fd");
        table_ss.getRange(2, 2, output.length, 1).setBackground("#f1f8e9");
        table_ss.getRange(2, output[0].length, output.length, 2).setBackground("#e8f5e9");
};*/
