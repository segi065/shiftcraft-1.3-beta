function shift_staff_modal() {
    const template = HtmlService.createTemplateFromFile('11_shift_staff');
    const html = template.evaluate().setWidth(300).setHeight(400);
    SpreadsheetApp.getUi().showModalDialog(html, 'シフト調整_スタッフ別');
};

function shift_staff_generate(week: string){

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
    
    const shift_data = getsheet("shift_data").getRange("B3:E"+getsheet("shift_data").getLastRow()).getValues();
    shift_data.map(row => {
        row[1] = new Date(row[1]).toLocaleDateString('ja-JP', {year: 'numeric', month: '2-digit', day: '2-digit' });
    })

    const output_data: string[][] = [];
    output_data.push(["名前", ...dates, "合計時間"]);

    staff.forEach((name: string) => {
        const row: string[] = [name];
        let total = 0;

        const data_name = shift_data.filter(r => r[0] === name);

        dates.forEach(date => {
            const data_name_date = data_name.filter(r => r[1] === date);
            const cell: string[] = [];

            data_name_date.forEach(data_row => {
                let total_start = new Date(data_row[2]).getHours() * 60 + new Date(data_row[2]).getMinutes();
                let total_end = new Date(data_row[3]).getHours() * 60 + new Date(data_row[3]).getMinutes();
                if(new Date(data_row[3]).getHours() < 9) {
                    total_end += 24 * 60;
                }
                total += total_end - total_start;
                
                const start = new Date(data_row[2]).toLocaleTimeString('ja-JP', {hour: '2-digit', minute: '2-digit'});
                const end = new Date(data_row[3]).toLocaleTimeString('ja-JP', {hour: '2-digit', minute: '2-digit'});
                cell.push(start+"-"+end);
            })

            row.push(cell.join("\n"));
        });

        const total_hour = Math.floor(total / (60));
        const total_min = Math.floor((total % (60)));

        row.push(`${total_hour}時間${total_min}分`);
        output_data.push(row);
    });

    const table_ss = getsheet('shift_staff');
    table_ss.clear();
    table_ss.getRange(2, 2, output_data.length, output_data[0].length).setValues(output_data);
    sheet_format(table_ss, output_data.length, output_data[0].length);
    table_ss.getRange(2, output_data[0].length +1, output_data.length, 1).setBackground("#f1f8e9");

    move_sheet('shift_staff');
};