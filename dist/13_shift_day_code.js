"use strict";
function shift_day_modal() {
    daydecide_dialog("day", "シフト調整 日程選択");
}
;
function shiftcraft_day_decide(day) {
    move_sheet("shift_day");
    shiftcraft_oneday(day);
}
;
function shiftcraft_oneday(day) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const date = new Date(day).toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });
    const staff = getsheet('staff').getRange("B3:B" + getsheet('staff').getLastRow()).getValues().map(row => row[0]);
    const shift_data = getsheet("shift_data").getRange("B3:E" + getsheet("shift_data").getLastRow()).getValues();
    shift_data.map(row => {
        if (row[1] instanceof Date && row[2] instanceof Date && row[3] instanceof Date) {
            row[1] = new Date(row[1]).toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });
            row[2] = new Date(row[2]).toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
            row[3] = new Date(row[3]).toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
        }
    });
    const shift_output = [];
    shift_output.push([date, "09時", "10時", "11時", "12時", "13時", "9-14時", "14時", "15時", "16時", "17時", "14-18時", "18時", "19時", "20時", "21時", "18-22時", "22時", "23時", "00時", "01時", "02時", "03時", "04時", "05時", "06時", "07時", "08時", "22-9時", "合計時間"]);
    const color_output = [];
    const row = [];
    row.push("#f1f8e9");
    for (let hour = 0; hour < 24; hour++) {
        row.push("#e3f2fd");
    }
    ;
    row.splice(6, 0, "#f9e2e2");
    row.splice(11, 0, "#f9e2e2");
    row.splice(16, 0, "#f9e2e2");
    row.push("#f9e2e2");
    row.push("#f1f8e9");
    color_output.push(row);
    staff.forEach((name, index) => {
        let shift_row = [name];
        const shift_data_name = shift_data.filter(row => row[0] === name && row[1] === date);
        for (let hour = 0; hour < 24; hour++) {
            shift_row.push("");
        }
        ;
        let total = 0;
        shift_data_name.forEach(row => {
            let [sh, sm] = row[2].split(":").map(Number);
            let [eh, em] = row[3].split(":").map(Number);
            sh = sh - 8;
            eh = eh - 8;
            for (let time = sh; time < eh; time++) {
                if (time === sh) {
                    if (sm === 0) {
                        shift_row[time] = ("1");
                    }
                    else if (sm === 30) {
                        shift_row[time] = ("5");
                    }
                    ;
                }
                else if (time !== sh) {
                    shift_row[time] = ("1");
                }
                ;
            }
            ;
            if (em === 30) {
                shift_row[eh] = ("5");
            }
            ;
        });
        const row_number = index + 3;
        shift_row.splice(6, 0, `=SUMPRODUCT((C${row_number}:G${row_number}=1)*1+(C${row_number}:G${row_number}=5)*0.5)`);
        shift_row.splice(11, 0, `=SUMPRODUCT((I${row_number}:L${row_number}=1)*1+(I${row_number}:L${row_number}=5)*0.5)`);
        shift_row.splice(16, 0, `=SUMPRODUCT((N${row_number}:Q${row_number}=1)*1+(N${row_number}:Q${row_number}=5)*0.5)`);
        shift_row.push(`=SUMPRODUCT((S${row_number}:AC${row_number}=1)*1+(S${row_number}:AC${row_number}=5)*0.5)`);
        shift_row.push(`=SUM(H${row_number},M${row_number},R${row_number},AD${row_number})&"時間"`);
        shift_output.push(shift_row);
        let color_row = [];
        color_row.push("#f1f8e9");
        for (let hour = 0; hour < 24; hour++) {
            color_row.push("");
        }
        ;
        const sheet = ss.getSheetByName(name);
        if (!sheet || sheet.getLastRow() === 0) {
            color_row.splice(6, 0, "#f9e2e2");
            color_row.splice(11, 0, "#f9e2e2");
            color_row.splice(16, 0, "#f9e2e2");
            color_row.push("#f9e2e2");
            color_row.push("#f1f8e9");
            color_output.push(color_row);
            return;
        }
        ;
        const request_data = sheet.getRange("B3:D" + sheet.getLastRow()).getValues();
        const request_data_date = request_data.filter(row => {
            if (row[0] instanceof Date) {
                row[0] = new Date(row[0]).toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });
                return row[0] === date;
            }
        });
        request_data_date.map(row => {
            row[0] = new Date(row[0]).toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });
            row[1] = new Date(row[1]).toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
            row[2] = new Date(row[2]).toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
        });
        request_data_date.forEach(row => {
            let [sh, sm] = row[1].split(":").map(Number);
            let [eh, em] = row[2].split(":").map(Number);
            sh = sh - 8;
            eh = eh - 8;
            for (let time = sh; time < eh; time++) {
                color_row[time] = "#fff1c6";
            }
            ;
        });
        color_row.splice(6, 0, "#f9e2e2");
        color_row.splice(11, 0, "#f9e2e2");
        color_row.splice(16, 0, "#f9e2e2");
        color_row.push("#f9e2e2");
        color_row.push("#f1f8e9");
        color_output.push(color_row);
    });
    let shift_endrow = [];
    shift_endrow.push("合計時間");
    for (let col = 3; col < 29 + 3; col++) {
        shift_endrow.push(`=SUMPRODUCT((R3C${col}:R${staff.length + 2}C${col}=1)*1+(R3C${col}:R${staff.length + 2}C${col}=5)*0.5)`);
    }
    ;
    shift_endrow[6] = `=SUM(R3C8:R${staff.length + 2}C8)`;
    shift_endrow[11] = `=SUM(R3C13:R${staff.length + 2}C13)`;
    shift_endrow[16] = `=SUM(R3C18:R${staff.length + 2}C18)`;
    shift_endrow[28] = `=SUM(R3C30:R${staff.length + 2}C30)`;
    shift_endrow[29] = `=SUM(R${staff.length + 3}C8,R${staff.length + 3}C13,R${staff.length + 3}C18,R${staff.length + 3}C30)&"時間"`;
    shift_output.push(shift_endrow);
    const color_endrow = [];
    color_endrow.push("#f1f8e9");
    for (let col = 3; col < 28 + 3; col++) {
        color_endrow.push("#f9e2e2");
    }
    ;
    color_endrow.push("#f1f8e9");
    color_output.push(color_endrow);
    const time_output = [];
    for (let t = 0; t < 24; t++) {
        const hour = (t + 9) % 24;
        for (let minute of [0, 30]) {
            time_output.push(hour + ":" + minute);
        }
    }
    ;
    const staff_output = staff.map(name => [name]);
    const table_ss = getsheet('shift_day');
    table_ss.clear();
    table_ss.getRange(2, 2, shift_output.length, shift_output[0].length).setValues(shift_output);
    table_ss.getRange(2, 2, color_output.length, color_output[0].length).setBackgrounds(color_output);
    table_ss.getRange(2, 2, shift_output.length, shift_output[0].length).setFontSize(12);
    table_ss.getRange(2, 2, shift_output.length, shift_output[0].length).setBorder(true, true, true, true, true, true);
    table_ss.getRange(2, 2, shift_output.length, shift_output[0].length).setHorizontalAlignment("center");
    table_ss.getRange(2, 2, shift_output.length, shift_output[0].length).setVerticalAlignment("middle");
    console.log(shift_output.length, shift_output[0].length);
    console.log(color_output.length, color_output[0].length);
    /*table_ss.getRange("B2").setValue(date);
    table_ss.getRange(2,3,1,time_output.length).setValues([time_output]);
    table_ss.getRange(3,2,staff_output.length,1).setValues(staff_output);
    table_ss.getRange(3, 3, shift_output.length, shift_output[0].length).setValues(shift_output);
    table_ss.getRange(3, 3, color_output.length, color_output[0].length).setBackgrounds(color_output);
    sheet_format(table_ss, shift_output.length+1, shift_output[0].length+1);*/
    //table_ss.getRange(2, shift_output[0].length+1, shift_output.length+1, 1).setBackground("#f1f8e9");
    /*table_ss.getRange(2, 2, output.length, output[0].length).setValues(output);
        table_ss.getRange(2, 2, output.length, output[0].length).setFontSize(12);
        table_ss.getRange(2, 2, output.length, output[0].length).setBorder(true, true, true, true, true, true);
        table_ss.getRange(2, 2, output.length, output[0].length).setHorizontalAlignment("center");
        table_ss.getRange(2, 2, output.length, output[0].length).setVerticalAlignment("middle");
        table_ss.getRange(2, 2, 1, output[0].length).setBackground("#e3f2fd");
        table_ss.getRange(2, 2, output.length, 1).setBackground("#f1f8e9");
        table_ss.getRange(2, output[0].length+1, output.length, 1).setBackground("#e8f5e9");

    const request_data = getsheet('shiftrequest_time').getRange("B2:I"+getsheet('shiftrequest_time').getLastRow()).getValues();

    console.log(request_data[0]);
    console.log(Utilities.formatDate(new Date(request_data[0][1]), "Asia/Tokyo", "yyyy/MM/dd"));
    console.log(date);
    const request_dayindex = request_data[0].findIndex((d: string) => Utilities.formatDate(new Date(d), "Asia/Tokyo", "yyyy/MM/dd") === date);
    const request_daydata = request_data.map(row => row[request_dayindex]);

    const colors: string[][] = [];
    staff.forEach((name: string, i: number) => {
        let row : string[] = [];
        console.log(request_daydata);
        request_daydata.slice(1).forEach((cell: string, i: number) => {
            if (!cell) {
                row.push("");
                return;
            };
            const names = cell.split("\n").map((n: string) => n.trim());
            if (names.includes(name.trim())) {
                row.push("#e3f2fd");
            } else {
                row.push("");
            };
        });
        colors.push(row);
    });
    console.log(colors);
    table_ss.getRange(3, 3, colors.length, colors[0].length).setBackgrounds(colors);*/
}
;
function shift_day_save() {
    const ss = getsheet('shift_day');
    const shift_sheet = getsheet("shift_data");
    const day = ss.getRange("B2").getValue().toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' });
    const sheet_data = ss.getRange("B3:AC" + ss.getLastRow()).getValues();
    const data = sheet_data.map(row => row.filter((a, i) => i !== 6 && i !== 11 && i !== 16));
    data.pop();
    let result = [];
    data.forEach(datarow => {
        const name = datarow[0];
        let start = "";
        let end = "";
        for (let i = 1; i < datarow.length; i++) {
            if (datarow[i] === 1) {
                if (start === "") {
                    start = i + 8 + ":00";
                }
                ;
            }
            else if (datarow[i] === 5) {
                if (start === "") {
                    start = i + 8 + ":30";
                }
                else {
                    end = i + 8 + ":30";
                    result.push(["", name, day, start, end]);
                    start = "";
                    end = "";
                }
            }
            else {
                if (start !== "") {
                    let end = i + 8 + ":00";
                    result.push(["", name, day, start, end]);
                    start = "";
                    end = "";
                }
            }
        }
    });
    const shift_data = shift_sheet.getDataRange().getValues();
    console.log(shift_data.length);
    for (let i = shift_data.length - 1; i >= 0; i--) {
        console.log(i, new Date(shift_data[i][2]).toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' }), day);
        if (new Date(shift_data[i][2]).toLocaleDateString('ja-JP', { year: 'numeric', month: '2-digit', day: '2-digit' }) === day) {
            console.log(shift_data[i]);
            shift_sheet.deleteRow(i + 1);
        }
        ;
    }
    ;
    result.forEach(row => {
        shift_sheet.appendRow(row);
    });
    sheet_format(shift_sheet, shift_sheet.getLastRow() - 1, shift_sheet.getLastColumn() - 1);
}
;
