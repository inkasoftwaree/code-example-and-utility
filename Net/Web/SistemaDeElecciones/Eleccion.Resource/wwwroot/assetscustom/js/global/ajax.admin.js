"use strict";
window.addEventListener('unhandledrejection', function (event) {
    if (!event.reason.title) {
        msgPeligro(event.reason);
        console.error("Promise rejected; promise:");
        console.error(event.promise);
       
    }
    event.preventDefault();
});

window.onerror = function (message, url, line, col, error) {
    msgPeligro(message);
    console.error(`${message}\n At ${line}:${col} of ${url}`);
};

var startAjax = () => {
    _("#mz_overlay").show();
};

var endAjax = () => {
    _("#mz_overlay").hide();
};

var mensajeAjax = msg => {
    showMsg(msg);
};

async function postV(url, customOption) {
    let defaultOption = extend(mz.ajax.defaultOption, { method: mz.ajax.method.post, responseType: mz.ajax.responseType.json });
    return MzAjax(url, defaultOption, customOption);
}


async function getV(url, customOption) {
    let defaultOption = mz.ajax.defaultOption;
    return MzAjax(url, defaultOption, customOption);
}
