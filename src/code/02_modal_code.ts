function dialog(message: string) {
    SpreadsheetApp.getUi().alert(message);
};

function dialog_btn(message: string) {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(message, ui.ButtonSet.OK_CANCEL);
    return response === ui.Button.OK;
};

function daydecide_dialog(type: string, title: string){
    const template = HtmlService.createTemplateFromFile("02_ss_modal");
    template.type = type;

    const html = template.evaluate().setWidth(200).setHeight(100);
    SpreadsheetApp.getUi().showModalDialog(html, title);
};