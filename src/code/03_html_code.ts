function doGet(e : GoogleAppsScript.Events.DoGet) {
    const page = e.parameter.page || "none";
    const token = e.parameter.token;

    if (create_token(page) !== token) {
        const template = HtmlService.createTemplateFromFile("50_error");
        template.page = page;
        template.token = token;
        return template.evaluate()
            .setTitle("エラー")
            .addMetaTag("viewport", "width=device-width, initial-scale=1");
    };

    return page_list[page]();
};

const page_list : {[key: string]: () => GoogleAppsScript.HTML.HtmlOutput} = {
    "shift_form": () => {
        const template = HtmlService.createTemplateFromFile("10_shift_form");
        template.namelist = get_namelist();
        return template.evaluate()
            .setTitle("シフト調整 入力フォーム")
            .addMetaTag("viewport", "width=device-width, initial-scale=1");
    },
    "request_form": () => {
        const template = HtmlService.createTemplateFromFile("20_request_form");
        template.namelist = get_namelist();
        return template.evaluate()
            .setTitle("シフト希望 入力フォーム")
            .addMetaTag("viewport", "width=device-width, initial-scale=1");
    },
    "staff_form": () => {
        const template = HtmlService.createTemplateFromFile("30_staff_form");
        template.namelist = get_namelist();
        return template.evaluate()
            .setTitle("スタッフ 入力フォーム")
            .addMetaTag("viewport", "width=device-width, initial-scale=1");
    },
};

function create_token(name: string) {
    const secret = "0714";
    const token = Utilities.computeDigest(
        Utilities.DigestAlgorithm.SHA_256,
        Utilities.newBlob(name + secret).getBytes()
    );
    return Utilities.base64Encode(token);
};


/*function include(filename, data) {
    const template = HtmlService.createTemplateFromFile(filename);
    template.data = data ?? null;
    return template.evaluate().getContent();
};*/