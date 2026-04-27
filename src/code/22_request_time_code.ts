/*function request_tme_generate(week: string){

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staff = get_namelist();

    staff.forEach((name: string) => {
        const sheet = ss.getSheetByName(name);
        if (!sheet) {
            return;
        };
    })
    const request_data = getsheet('shiftrequest_form').getRange("B2:E"+getsheet('shiftrequest_form').getLastRow()).getValues();
    const ss = getsheet('shiftrequest_time');

    const dates = getdates();
    const request = request_data.slice(1).map(row => {
        return {
            name: row[0],
            date: Utilities.formatDate(new Date(row[1]), "Asia/Tokyo", "yyyy-MM-dd"),
            start: Number(new Date(row[2]).getHours()),
            end: Number(new Date(row[3]).getHours()),
        };
    });

    const output: any[][] = [];

    output.push([""].concat(dates));
    dates.forEach((date: string, index: number) => {

        for(let time = 0; time < 24; time++) {
            if (index === 0) output[time + 1] = [time + ":00"];

            let candidates = request.filter(person =>
                person.date === date &&
                person.start <= time &&
                person.end > time
            );
            
            output[time + 1][index + 1] =candidates.map(p => p.name).join("\n");
        };
    });

    ss.clear();
    ss.getRange(2, 2, output.length, output[0].length).setValues(output);
        ss.getRange(2, 2, output.length, output[0].length).setFontSize(12);
        ss.getRange(2, 2, output.length, output[0].length).setBorder(true, true, true, true, true, true);
        ss.getRange(2, 2, output.length, output[0].length).setHorizontalAlignment("center");
        ss.getRange(2, 2, output.length, output[0].length).setVerticalAlignment("middle");
        ss.getRange(2, 2, 1, output[0].length).setBackground("#e3f2fd");
        ss.getRange(2, 2, output.length, 1).setBackground("#f1f8e9");
};*/

function request_time_modal() {
    const template = HtmlService.createTemplateFromFile('22_request_time');
    const html = template.evaluate().setWidth(300).setHeight(400);
    SpreadsheetApp.getUi().showModalDialog(html, 'シフト希望_タイムテーブル型');
};

function request_time_generate(week: string) {

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staff = get_namelist();

    const week_match:any = week.match(/(\d{4})年\s*(\d{2})\/(\d{2})\s*~\s*(\d{2})\/(\d{2})/);
        if(!week_match) {
            throw new Error("日付の形式が正しくありません");
            return;
        };

    const start_date = new Date(week_match[1], week_match[2] - 1, week_match[3]);
    const end_date = new Date(week_match[1], week_match[4] - 1, week_match[5]);

    const dates: string[] = [];
    for(let d = start_date; d <= end_date; d.setDate(d.getDate() + 1)) {
        dates.push(d.toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' }));
    };

    const sheet_write: string[][] = [];
    sheet_write.push(["名前", ...dates]);

    const hours = [];

    for(let t = 9; t < 33; t++) {
        let h = t%24;
        for(let m of [0, 30]) {
            hours.push(h.toString().padStart(2, "0") + ":" + m.toString().padStart(2, "0"));
        };
    };

    const staff_data: ( string | Date)[][] =[];
    staff.forEach(name => {
        const sheet = ss.getSheetByName(name);
        if(!sheet || sheet.getLastRow() === 0) {
            return;
        };
        const sheet_data = sheet.getRange("B2:F"+sheet.getLastRow()).getValues();
        
        sheet_data.forEach(row => {
            let data = row;
            data.unshift(name);
            staff_data.push(data);
        });
    });
    staff_data.map(row => {
        if(row[1] instanceof Date && row[2] instanceof Date && row[3] instanceof Date){
            row[1] = row[1].toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });
            row[2] = row[2].toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
            row[3] = row[3].toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
        };
    });

    console.log(staff_data);

    hours.forEach(hour => {
        const sheet_write_row: string[] = [hour];

        dates.forEach(date => {

            const cell:string[] = [];
            staff_data.forEach(data => {
                if(data[1] === date) {
                    if(data[2] <= hour && data[3] > hour) {
                        cell.push(data[0]);
                    }
                };
            })
            if(cell.length === 0) {
                cell.push("");
            };
            sheet_write_row.push(cell.join("\n"));
        });
        sheet_write.push(sheet_write_row);
    });

    const array = sheet_write[0].map((_, index) =>
        sheet_write.map(row => row[index])
    );
    const table_ss = getsheet('request_time');
    table_ss.clear();
    table_ss.getRange(2, 2, sheet_write.length, sheet_write[0].length).setValues(sheet_write);
    sheet_format(table_ss, sheet_write.length, sheet_write[0].length);

    move_sheet('request_time');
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
