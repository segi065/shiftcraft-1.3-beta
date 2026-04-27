function shift_time_modal() {
    const template = HtmlService.createTemplateFromFile('12_shift_time');
    const html = template.evaluate().setWidth(300).setHeight(400);
    SpreadsheetApp.getUi().showModalDialog(html, 'シフト調整_タイムテーブル型');
};

function shift_time_generate(week: string){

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
    
    const times: number[] = [];

    for(let h = 9; h < 33; h++) {
        for(let m of [0, 30]) {
            times.push(h*60 + m);
        };
    }
    const shift_data = getsheet("shift_data").getRange("B3:E"+getsheet("shift_data").getLastRow()).getValues();
    shift_data.map(row => {
        row[1] = new Date(row[1]).toLocaleDateString('ja-JP', {year: 'numeric', month: '2-digit', day: '2-digit' });
    })

    const output_data: string[][] = [];
    const output_time: string[] = [];
    times.forEach(time => {
        if (time >= 24 * 60) {
            time -= 24 * 60;
        }
        const hour = Math.floor(time / 60).toString().padStart(2, "0");
        const minute = (time % 60).toString().padStart(2, "0");
        output_time.push(`${hour}:${minute}`);
    })
    console.log(output_time);
    output_data.push(["時間", ...output_time]);

    dates.forEach(date => {
        const data_date = shift_data.filter(r => r[1] === date);
        data_date.map(row => {
            row[2] = new Date(row[2]).getHours() * 60 + new Date(row[2]).getMinutes();
            if(new Date(row[3]).getHours() < 9) {
                row[3] = 24 * 60 + new Date(row[3]).getHours() * 60 + new Date(row[3]).getMinutes();
            }else {
            row[3] = new Date(row[3]).getHours() * 60 + new Date(row[3]).getMinutes();
            }            
        });

        const output_row: string[] = [date];
        times.forEach(time => {
            const data_date_time = data_date.filter(r => r[2] <= time && time < r[3]);
            const cell: string[] = data_date_time.map(r => r[0]);

            output_row.push(cell.join("\n"));
        });
        output_data.push(output_row);
    });
    const array = output_data[0].map((_, index) =>
        output_data.map(row => row[index])
    );
    const table_ss = getsheet('shift_time');
    table_ss.clear();
    table_ss.getRange(2, 2, array.length, array[0].length).setValues(array);
    sheet_format(table_ss, array.length, array[0].length);
    
    move_sheet('shift_time');
};