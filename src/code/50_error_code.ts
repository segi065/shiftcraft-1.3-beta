function error(message: string) {
    const ss = getsheet('error_log');
    ss.getRange("A1").setValue(new Date());
    ss.getRange("A2").setValue(message);

    ss.getRange("A1:A2").setFontSize(16);
    ss.getRange("A2").setBackground("#f01c3b");
    ss.autoResizeColumn(1);
}

function error_log_move() {
    const ss = getsheet('error_log');
    ss.insertRowBefore(1);
    ss.insertRowBefore(1);
    PropertiesService.getScriptProperties().deleteProperty("error_count");
};

function check_error(page: string, token: string) {
    console.log("page: " + page);
    console.log("token: " + token);

    const props = PropertiesService.getScriptProperties();
    let count = Number(props.getProperty("error_count")) || 0;
    count++;

    props.setProperty("error_count", count.toString());
    console.log("Error count: " + count);

    if (count >= 5) {
        error("不正アクセスが複数回検出されました。管理者に連絡してください。");
    };
};
