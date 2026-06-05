"use strict";

/**
    * get value for field nested object json
    * @param   {object} entity object json
    * @param   {string} key value key concat point
    * @returns {string}  
 */
var keyJson = function (entity, key) {
    key = key.replace(/\[(\w+)\]/g, '.$1'); // convert indexes to properties
    key = key.replace(/^\./, '');           // strip a leading dot
    var a = key.split('.');
    for (var i = 0, n = a.length; i < n; ++i) {
        var k = a[i];
        if (k in entity) {
            entity = entity[k];
        } else {
            return;
        }
    }
    return entity;
}


/**
    * Set language app
    * @param   {string} lang laguage
    * @returns {string}
 */
var MzGetLang = (lang = undefined) => {
    if (lang) {
        localStorage.setItem('zlang', lang);
    }
    lang = localStorage.getItem("zlang");
    if (lang) {
        return lang;
    } else {
        localStorage.setItem('zlang', "esPe");
        return "esPe";
    }
};

/**
    * Verify value is null or Empty
    * @param   {string} value for verify
    * @returns {boolean}
 */
var isNullOrEmpty = value => {
    if (value === undefined || value === null) return true;
    if (value.length === 0) return true;
    if (/^\s*$/.test(value)) return true;
    return false;
};

/**
    * Return value remove space char value
    * @param   {string} text for evaluate
    * @returns {string} 
 */
var trim = text => {
    return isNullOrEmpty(text) ? "" : text;
};

/**
    * Convert string to Int
    * @param   {string} text for evaluate
    * @returns {int}
 */
var toInt = text => {
    if (isNullOrEmpty(text)) { return null; }
    if (isNaN(text)) { return null; }
    return parseInt(text, 10);
};

///**
//    * Convert string to decimal
//    * @param   {string} text for evaluate
//    * @param   {int} qtDecimal number decimal
//    * @returns {float}
// */
//function toFixedNumber(num, digits, base) {
//    var pow = Math.pow(base || 10, digits);
//    return Math.round(num * pow) / pow;
//}

/**
    * Convert string to decimal
    * @param   {string} text for evaluate
    * @param   {int} qtDecimal number decimal 
    * @param   {int} base base
    * @returns {float}
 */
var toFloat = (text, qtDecimal = 4, base = 10) => {
    if (isNullOrEmpty(text)) { return 0; }
    let res = parseFloat(text);
    if (isNaN(res)) { return 0; }

    let pow = Math.pow(base, qtDecimal);
    return Math.round(res * pow) / pow;

    //return parseFloat(text).toFixed(qtDecimal);

    //if (isNaN(text)) { return 0; }

    //isNaN(x)
};

/**
    * Convert string to function
    * @param   {string} text function name
    * @param   {context} context
    * @returns {function}
 */
var stringToFunction = (text, context) => {
    let namespaces = text.split(".");
    let func = namespaces.pop();
    for (let i = 0; i < namespaces.length; i++) {
        context = context[namespaces[i]];
    }
    return context[func];
};

/**
    * Execute string function name
    * @param   {string} text function name
    * @param   {context} context
    * @returns {function}
 */
var executeFunctionByName = function (text, context/*, args */) {
    let target = arguments[2];
    let args = Array.prototype.slice.call(arguments, 3);
    return stringToFunction(text, context).apply(target, args);
};


/**
 * Adds time to a date. Modelled after MySQL DATE_ADD function.
 * Example: dateAdd(new Date(), 'minutes', 30)  //returns 30 minutes from now.
 * 
 * @param date  Date to start with
 * @param interval  One of: year, quarter, month, week, day, hour, minute, second
 * @param units  Number of units of the given interval to add.
 */
function dateAdd(date, interval, units) {
    if (!(date instanceof Date))
        return undefined;
    let ret = new Date(date); //don't change original date
    let checkRollover = function () { if (ret.getDate() != date.getDate()) ret.setDate(0); };
    switch (String(interval).toLowerCase()) {
        case 'year': ret.setFullYear(ret.getFullYear() + units); checkRollover(); break;
        case 'quarter': ret.setMonth(ret.getMonth() + 3 * units); checkRollover(); break;
        case 'month': ret.setMonth(ret.getMonth() + units); checkRollover(); break;
        case 'week': ret.setDate(ret.getDate() + 7 * units); break;
        case 'day': ret.setDate(ret.getDate() + units); break;
        case 'hour': ret.setTime(ret.getTime() + units * 3600000); break;
        case 'minute': ret.setTime(ret.getTime() + units * 60000); break;
        case 'second': ret.setTime(ret.getTime() + units * 1000); break;
        default: ret = undefined; break;
    }
    return ret;
}


/**
    * Format string date 
    * @param   {string} text string date
    * @returns {string}
 */
var fechaHora = text => {
    if (nvl(text, '') !== '') {
        let anio = text.substr(0, 4);
        let mes = text.substr(4, 2);
        let dia = text.substr(6, 2);
        return dia.toString() + "/" + mes.toString() + "/" + anio.toString();
    } else {
        return "";
    }
};
/**
    * Format string date 
    * @param   {string} text string date
    * @returns {string}
 */
var fechaBd = text => {
    if (nvl(text, '') !== '') {
        return replaceAll(text, "-", "");
    } else {
        return "";
    }
};

function replaceAll(str, find, replace) {
    return str.replace(new RegExp(escapeRegExp(find), 'g'), replace);
}
function escapeRegExp(string) {
    return string.replace(/[.*+\-?^${}()|[\]\\]/g, '\\$&'); // $& means the whole matched string
}


/**
    * Remove variable null or undefined for json object
    * @param   {object} data object json
    * @returns {object}
 */
var cleanD = data => {
    for (let propName in data) {
        if (data[propName] === null || data[propName] === undefined) {
            delete data[propName];
        }
    }
    return data
};

/**
    * Conver string to object json
    * @param   {string} text string json
    * @returns {object}
 */
var jsonParse = text => {
    if (isNullOrEmpty(text)) {
        return null;
    }
    if (typeof text === "string") {
        try {
            let obj = JSON.parse(text);
            return obj;
        } catch (e) {
            return null;
        }
    } else {
        return text;
    }
}

/**
    * Conver object to string
    * @param   {object} text object json
    * @returns {string}
 */
var jsonStringify = text => {
    return JSON.stringify(text);
};


/**
    * Conver null or empty value to custom value
    * @param   {object} value value evaluate
    * @returns {object}
 */
var nvl = (value, valueOk) => {
    return isNullOrEmpty(value) ? valueOk : value;
};

/**
    * Concat two or more object json into one object json
    * @param   {boolean} [deep] indicate evaluate child object
    * @param   {Array} args array object json
    * @param   {boolean} [deleteNullAndUndefined] indicate is remove null or empty property
    * @returns {object}
 */
var extend = (...args) => {
    // Variables
    let extended = {};
    let deep = false;
    let deleteNullAndUndefined = true;
    let i = 0;
    let length = args.length;
    //args = cleanD(args);
    // Check if a deep merge
    if (Object.prototype.toString.call(args[0]) === '[object Boolean]') {
        deep = args[0];
        i++;
    }
    if (Object.prototype.toString.call(args[args.length - 1]) === '[object Boolean]') {
        deleteNullAndUndefined = args[args.length - 1];
        delete args[args.length - 1];
        length = args.length;
    }
    // Merge the object into the extended object
    let merge = function (obj) {
        for (var prop in obj) {
            if (Object.prototype.hasOwnProperty.call(obj, prop)) {
                // If deep merge and property is an object, merge properties
                if (deep && Object.prototype.toString.call(obj[prop]) === '[object Object]') {
                    extended[prop] = extend(true, extended[prop], obj[prop]);
                } else {
                    if (deleteNullAndUndefined) {
                        if (obj[prop] !== null && obj[prop] !== undefined) {
                            extended[prop] = obj[prop];
                        }
                    } else {
                        extended[prop] = obj[prop];
                    }
                }
            }
        }
    };
    // Loop through each object and conduct a merge
    for (; i < length; i++) {
        let obj = args[i];
        merge(obj);
    }
    return extended;
};


/**
    * Create elemet html
    * @param   {string} el type element html    
    * @param   {Array} attrs array for atributes element
    * @returns {element}
 */
var createEl = (el, attrs) => {
    let element = document.createElement(el);
    for (let val in attrs) {
        element.setAttribute(val, attrs[val]);
    }
    return element;
}


/**
    * Help for standart name element the form   
 */
class prefijElementStandart {

    prefijRol = "";

    constructor(id) {
        this.id = id;
    }

    set setPrefijRol(rol) {
        this.prefijRol = rol;
    }

    get getPrefijRol() {
        return this.prefijRol;
    }

    get getPrefijRol() {
        return this.prefijRol;
    }

    get tool() {
        return `#Tool${this.id}Container`;
    }

    get filter2() {
        return `#Content${this.id}Filter2`;
    }

    filter2Y = idElement => {
        return this.filter2 + " #" + idElement;
    }

    get title() {
        return `#Title${this.id}Container`;
    }

    get container() {
        return `#Content${this.id}Container`;
    }

    containerY = idElement => {
        return this.container + " #" + idElement;
    }

    get containerNuevo() {
        return this.container + ` #Btn${this.id}Nuevo`;
    }

    get filterHeader() {
        return `#FilterHeader${this.id}Container`;
    }

    filterHeaderY = idElement => {
        return this.filterHeader + " #" + idElement;
    }

    get filterHeaderReset() {
        return this.filterHeader + ` #Btn${this.id}FilterReset`;
    }

    get filterHeaderFilter() {
        return this.filterHeader + ` #Btn${this.id}Filter`;
    }

    get all() {
        return `#All${this.id}Container`;
    }

    get table() {
        return `Tbl${this.id}`;
    }

    allY = idElement => {
        return this.all + " #" + idElement;
    }

    get breadCrumb() {
        return `#BreadCrumb${this.id}Container`;
    }

    get nameSpace() {
        return this.id.toLowerCase() + ".";
    }

    pageActive = () => {
        let data = {};
        let pageActive = _(`#PgActive${this.table}`)[0];
        if (pageActive) {
            data = jsonParse(pageActive.getAttribute("data-activepage"));
        }

        let pageSize = _(`#PgSize${this.table}`)[0];
        if (pageSize) { data.PageSize = toInt(pageSize.value); }

        return data;
    };

}


/**
    * Append html element to Form the json object
    * @param {object} form form html  
    * @returns {object}
 */
var appendJson = form => {
    let data = jsonParse(form.getAttribute("data-codigo"));
    for (let key in data) {
        let value = data[key];
        let input = createEl("input", { type: "hidden", name: key, value: value })
        form.appendChild(input);
    }

    //for (let i = 0; i < data.length; i++) {
    //    let obj = data[i];
    //    for (let key in obj) {
    //        let value = obj[key];
    //        let input = createEl("input", { type: "hidden", name: key, value: value })
    //        form.appendChild(input);
    //    }
    //}
};

/**
    * Convert element html to object json
    * @param   {string} selectorContainer string selector
    * @returns {object}
 */
var toJson = selectorContainer => {
    let container = _(selectorContainer)[0];

    if (isNullOrEmpty(container)) { return {}; }

    let isForm = false, isDiv = false, isUl = false;
    //isButton = false, isA = false, isSelect = false, isI = false,
    //var container = document.getElementById('#my-element');
    if (container.nodeName.toLowerCase() === "form") { isForm = true; }
    else if (container.nodeName.toLowerCase() === "button") { isButton = true; }
    else if (container.nodeName.toLowerCase() === "a") { isA = true; }
    else if (container.nodeName.toLowerCase() === "select") { isSelect = true; }
    else if (container.nodeName.toLowerCase() === "i") { isI = true; }
    else if (container.nodeName.toLowerCase() === "div") { isDiv = true; }
    else if (container.nodeName.toLowerCase() === "ul") { isUl = true; }

    let returnArray = {};

    /*
        data-id-field => data-mz-name-field
        data-id-field-value, data-name-field => data-mz-value-field
         => data-mz-type-field
        => data-type => json, int, float     
    */
    let nameEl = null, typeEl = null;
    let nameField = null, typeField = null, valueField = null;
    if (isForm || isDiv) {
        _("input, select, textarea", container).each(target => {
            nameEl = target.id || target.name;
            typeEl = target.getAttribute("data-type");
            nameField = target.getAttribute("data-mz-name-field");
            typeField = target.getAttribute("data-mz-type-field");
            valueField = target.getAttribute("data-mz-value-field");

            let nodeName = target.nodeName.toLowerCase();

            if (nodeName === "input") {
                let inputType = target.type.toLowerCase();
                if (inputType === "checkbox") {
                    returnArray[nameEl] = target.checked === true ? 1 : 0;
                } else if (inputType === "radio") {
                    if (target.checked == true) {
                        returnArray[nameEl] = target.value;
                    }
                    //document.querySelector('input[name="rate"]:checked').value;                    
                } else {
                    if (!isNullOrEmpty(target.value)) {
                        switch (inputType) {
                            case "hidden":
                                if (typeEl === "json") {
                                    returnArray = extend(returnArray, jsonParse(target.value));
                                } else {
                                    if (!isNullOrEmpty(nameEl)) {
                                        returnArray[nameEl] = target.value;
                                    }
                                }
                                break;
                            case "text":
                            case "datetime":
                            case "datetime-local":
                            case "date":
                            case "password":
                            case "email":
                            case "tel":
                            case "file":
                            case "url":
                            case "color":
                            case "time":
                                if (typeEl === "json") {
                                    returnArray = extend(returnArray, jsonParse(target.value));
                                } else {
                                    if (!isNullOrEmpty(nameEl)) {
                                        returnArray[nameEl] = target.value;
                                    }
                                }
                                break;
                            case "number":
                                if (!isNullOrEmpty(nameEl)) {
                                    if (typeEl === 'float') {
                                        returnArray[nameEl] = toFloat(target.value);
                                    } else {
                                        returnArray[nameEl] = toInt(target.value);
                                    }
                                }
                                break;
                            default:
                        }
                    }
                }

                /*Campos personalizados*/
                if (nameField) {
                    if (!isNullOrEmpty(valueField)) {
                        if (typeField === "json") {
                            returnArray[nameField] = extend(returnArray, jsonParse(valueField));
                        } else if (typeField === "int") {
                            returnArray[nameField] = toInt(valueField);
                        } else {
                            returnArray[nameField] = valueField;
                        }
                    }
                }

            } else if (nodeName === "select") {
                if (!isNullOrEmpty(target.value)) {
                    if (typeEl === "int") {
                        returnArray[nameEl] = toInt(target.value);
                    } else {
                        returnArray[nameEl] = target.value;
                    }
                    if (nameField && target.options.length > 0) {
                        if (!isNullOrEmpty(target.options[target.selectedIndex].text)) {
                            returnArray[nameField] = target.options[target.selectedIndex].text;
                        }
                    }
                }
            } else if (nodeName === "textarea") {
                if (!isNullOrEmpty(target.value)) {
                    returnArray[nameEl] = target.value;
                }
            }
        });
        //let dataCodigo = _(selectorContainer).param(); // jsonParse(container.getAttribute("data-codigo"));
        returnArray = extend(returnArray, _(selectorContainer).param());
    }
    else if (isUl) {
        _("li", container).each(target => {
            nameField = target.getAttribute("data-mz-name-field");
            typeField = target.getAttribute("data-mz-type-field");
            valueField = target.getAttribute("data-mz-value-field");
            if (!isNullOrEmpty(valueField)) {
                if (nameField) {
                    returnArray[nameField] = toInt(valueField);
                }
            }
        });
        //let dataCodigo = jsonParse(container.getAttribute("data-codigo"));
        returnArray = extend(returnArray, _(selectorContainer).param());
    }

    return returnArray;
};

/**
    * Return action string for state save
    * @param {object} data object json
    * @returns {string}
 */
var saveState = data => {
    if (data.IdEstadoPagina === mz.estadoPagina.Nuevo) {
        return "Insert";
    } else if (data.IdEstadoPagina === mz.estadoPagina.Edicion) {
        return "Update";
    }
    return "";
};

/**
    * Create message floating the accept
    * @param {string} text string message
 */
var msgExito = (text = "Se guardaron los cambios.") => {// Error 200-299
    let msg = typeof text === "string" ? { status: 200, title: "Aceptado", detail: text } : text;
    return showMsg(msg);
};
/**
    * Create message floating the info
    * @param {string} text string message
 */
var msgInformacion = text => {// Error 100-199
    let msg = typeof text === "string" ? { status: 100, title: "Información", detail: text } : text;
    return showMsg(msg);
};
/**
    * Create message floating the warning
    * @param {string} text string message
 */
var msgAdvertencia = text => {// Error 300-499
    let msg = typeof text === "string" ? { status: 300, title: "Advertencia", detail: text } : text;
    return showMsg(msg);
}
/**
    * Create message floating the danger
    * @param {string} text string message
 */
var msgPeligro = text => {// Error 500-599
    let msg = typeof text === "string" ? { status: 500, title: "Error", detail: text } : text;
    return showMsg(msg);
};
/**
    * Create message floating the danger
    * @param {object} msg json
 */
var showMsg = (msg) => {
    let type = null, icon = null, delay = 1000;
    let detail = null;

    if (msg.status >= 100 && msg.status <= 199) { // Informational responses (100–199).
        type = 'info';
        icon = "<i class='fa-solid fa-circle-info text-primary fs-2x pe-2'></i>";
        detail = msg.detail;
    } else if (msg.status >= 200 && msg.status <= 299) { // Successful responses (200–299)
        type = 'success';
        icon = "<i class='fa-solid fa-circle-check text-success fs-2x pe-2'></i>";
        detail = msg.detail;
    } else if (msg.status >= 300 && msg.status <= 399) { // Redirects (300–399)
        type = 'warning';
        icon = "<i class='fa-solid fa-circle-exclamation text-warning fs-2x pe-2'></i>";
        detail = msg.detail;
    } else if (msg.status >= 400 && msg.status <= 499) { // Client errors (400–499)
        type = 'warning';
        icon = "<i class='fa-solid fa-circle-exclamation text-warning fs-2x pe-2'></i>";
        detail = msg.detail;
    } else if (msg.status >= 500 && msg.status <= 599) { // Server errors (500–599)
        type = 'error';
        icon = "<i class='fa-solid fa-xmark text-danger fs-2x pe-2'></i>";
        detail = `<dl class="row">       
        <dt class="col-sm-3">Instance:</dt>
        <dd class="col-sm-9">${msg.instance}</dd>
        <dt class="col-sm-3">Type:</dt>
        <dd class="col-sm-9">${msg.type}</dd>
        <dt class="col-sm-3">Detail:</dt>
        <dd class="col-sm-9">${msg.detail}</dd>
         </dl>`
    }

    let toastContent = createEl("div", {
        class: "toast",
        role: "alert",
        "aria-live": "assertive",
        "aria-atomic": "true"
    });

    let toastHeader = createEl("div", {
        class: "toast-header"
    });

    //toastHeader.innerHTML = `<img src="${mzlocation.getPath()}${pathImageToast}${icon}" class="h-20px me-3" />
    //                        <strong class="me-auto">${msg.title}</strong>
    //                        <small>status: ${msg.status}</small>
    //                        <button type="button" class="btn-close" data-bs-dismiss="toast" aria-label="Close"></button>`;
    toastHeader.innerHTML = `${icon} 
                            <strong class="me-auto">${msg.title}</strong>
                            <small>status: ${msg.status}</small>
                            <button type="button" class="btn-close" data-bs-dismiss="toast" aria-label="Close"></button>`;

    let toastBody = createEl("div", {
        class: "toast-body"
    });
    toastBody.innerHTML = detail;
    toastContent.append(toastHeader);
    toastContent.append(toastBody);
    _("#mzToast")[0].append(toastContent);

    toastContent.addEventListener('hidden.bs.toast', function () {
        this.remove()
    });

    let toast = new bootstrap.Toast(toastContent)
    toast.show();
    return false;
};


/**
    * Create message floating the danger
    * @param {object} msg json
 */
var showMsgProgress = () => {
    //msg.file, msg.value
    let type = "info", icon = "<i class='fa-solid fa-circle-info text-primary fs-2x pe-2'></i>", delay = 1000; //
   
    let toastContent = createEl("div", {
        class: "toast",
        role: "status",
        "aria-live": "assertive",
        "aria-atomic": "true",
        "data-bs-autohide": "false"
    });

    let toastHeader = createEl("div", {
        class: "toast-header"
    });
    //toastHeader.innerHTML = `<img src="${mzlocation.getPath()}${pathImageToast}${icon}" class="h-20px me-3" />
    //                        <strong class="me-auto">${msg.file}</strong>
    //                        <button type="button" class="btn-close" data-bs-dismiss="toast" aria-label="Close"></button>`;

    toastHeader.innerHTML = `${icon} 
                            <strong class="me-auto">Cargar archivo</strong>
                            <button type="button" class="btn-close" data-bs-dismiss="toast" aria-label="Close"></button>`;

    let toastBody = createEl("div", {
        class: "toast-body"
    });


    let divProgress = createEl("div", {
        class: "progress"
    });

    let divProgressBar = createEl("div", {
        class: "progress-bar",
        role: "progressbar",
        style: "width: 0%;",
        "aria-valuenow": "0",
        "aria-valuemin": "0",
        "aria-valuemax": "100"
    });
    divProgressBar.innerHTML = "0%";
    divProgress.append(divProgressBar);

    toastBody.append(divProgress);
    toastContent.append(toastHeader);
    toastContent.append(toastBody);
    _("#mzToast")[0].append(toastContent);

    toastContent.addEventListener('hidden.bs.toast', function () {
        this.remove();
    });


    let toast = new bootstrap.Toast(toastContent);
    toast.show();
    return toastContent;
};

/**
 * A collection of helper prototype for everyday DOM traversal, manipulation,
 * and event binding. Sort of a minimalist jQuery, mainly for demonstration 
 * purposes. MIT @ m3g4p0p
 */
window._ = (function (undefined) {

    /**
     * Duration constants
     * @type {Object}
     */
    const DURATION = {
        DEFAULT: 500
    }

    /**
     * Style constants
     * @type {Object}
     */
    const STYLE = {
        SHOW: 'block',
        HIDE: 'none'
    }

    /**
     * Style property constants
     * @type {Object}
     */
    const PROPERTY = {
        DISPLAY: 'display'
    }

    /**
     * Type constants
     * @type {Object}
     */
    const TYPE = {
        FUNCTION: 'function',
        STRING: 'string'
    }

    /**
     * Map elements to events
     * @type {WeakMap}
     */
    const eventMap = new WeakMap();

    /**
     * Function to fade an element
     * @param  {HTMLElement} element
     * @param  {Number} from
     * @param  {Number} to
     * @param  {Number} duration
     * @param  {Function} callback
     * @return {void}
     */
    const fade = function fade(element, from, to, duration, callback) {
        const start = window.performance.now();

        element.style.display = STYLE.SHOW;

        window.requestAnimationFrame(function step(timestamp) {
            const progress = timestamp - start;
            element.style.opacity = from + (progress / duration) * (to - from);

            if (progress < duration) {
                window.requestAnimationFrame(step);
            } else {
                if (element.style.opacity <= 0) {
                    element.style.display = STYLE.HIDE;
                }

                if (callback) {
                    callback.call(element);
                }
            }
        });
    }

    /**
     * The methods in the collection'S prototype
     * @type {Object}
     */
    const prototype = {

        ///////////////
        // Traversal //
        ///////////////

        /**
         * Check if a node is already contained in the collection
         * @param  {HTMLElement} element
         * @return {Boolean}
         */
        has(element) {
            return Array.from(this).includes(element);
        },

        /**
         * Add an element or a list of elements to the collection
         * @param   {mixed} element
         * @returns {this}
         */
        add(element) {
            //const elements = element.length !== undefined ? element : [element];
            const elements =
                Array.isArray(element) ? element
                    : element instanceof NodeList ? element
                        : [element];

            Array.from(elements).forEach(element => {
                if (element && !this.has(element)) {
                    Array.prototype.push.call(this, element);
                }
            });

            return this;
        },

        /**
         * Find descendants of the current collection matching a selector
         * @param  {String} selector
         * @return {this}
         */
        find(selector) {
            return Array.from(this).reduce(
                (carry, element) => carry.add(element.querySelectorAll(selector)),
                Object.create(prototype)
            );
        },

        /**
         * Filter the current collection by a selector or filter function
         * @param  {String|Function} selector
         * @return {this}
         */
        filter(selector) {
            return Object.create(prototype).add(
                Array.from(this).filter(
                    typeof selector === TYPE.FUNCTION
                        ? selector
                        : element => element.matches(selector)
                )
            );
        },

        /**
         * Get a collection containing the adjecent next siblings
         * of the current collection, optionally filtered by a selector
         * @param  {String|undefined} selector
         * @return {this}
         */
        next(selector) {
            return Object.create(prototype).add(
                Array.from(this)
                    .map(element => element.nextElementSibling)
                    .filter(element => element && (!selector || element.matches(selector)))
            );
        },

        /**
         * Get a collection containing the adjecent previous siblings
         * of the current collection, optionally filtered by a selector
         * @param  {String|undefined} selector
         * @return {this}
         */
        prev(selector) {
            return Object.create(prototype).add(
                Array.from(this)
                    .map(element => element.previousElementSibling)
                    .filter(element => element && (!selector || element.matches(selector)))
            );
        },

        /**
         * Get a collection containing the immediate parents of
         * the current collection, optionally filtered by a selector
         * @param  {String|undefined} selector
         * @return {this}
         */
        parent(selector) {
            return Object.create(prototype).add(
                Array
                    .from(this)
                    .map(element => element.parentNode)
                    .filter(element => !selector || element.matches(selector))
            );
        },

        /**
         * Get a collection containing the immediate parents of the
         * current collection, or, if a selector is specified, the next
         * ancestor that matches that selector
         * @param  {String|undefined} selector
         * @return {this}
         */
        parents(selector) {
            return Object.create(prototype).add(
                Array.from(this).map(function walk(element) {
                    const parent = element.parentNode

                    return parent && (!selector || parent.matches(selector))
                        ? parent
                        : walk(parent)
                })
            );
        },

        /**
         * Get a collection containing the immediate children of the
         * current collection, optionally filtered by a selector
         * @param  {String|undefined} selector
         * @return {this}
         */
        children(selector) {
            return Object.create(prototype).add(
                Array
                    .from(this)
                    .reduce((carry, element) => carry.concat(...element.children), [])
                    .filter(element => !selector || element.matches(selector))
            );
        },

        first() {
            return Array.from(this)[0];
        },

        //////////////////
        // Manipulation //
        //////////////////

        /**
         * Add a class to all elements in the current collection
         * @param   {String} className
         * @returns {this}
         */
        addClass(className) {
            Array.from(this).forEach(el => {
                el.classList.add(className);
            });

            return this;
        },

        param(entidad = null) {
            if (this.length === undefined || this.length === 0) return null;
            return jsonParse(this[0].getAttribute("data-codigo" + (entidad == null ? "" :"-" + entidad) ));
        },

        dataM(key, data = "xyzaustroliputecus") {
            if (data == "xyzaustroliputecus") {
                if (this.length === undefined || this.length === 0) return null;
                return this[0].getAttribute("data-mz-" + key);
            } else {
                let dataObj = typeof data !== TYPE.STRING ? jsonStringify(data) : data;
                Array.from(this).forEach(el => {
                    el.setAttribute("data-mz-" + key, dataObj);
                });
                return this;
            }
        },

        data(key, data = null) {
            if (data == null) {
                if (this.length === undefined || this.length === 0) return null;
                return this[0].getAttribute("data-" + key);
            } else {
                let dataObj = typeof data !== TYPE.STRING ? jsonStringify(data) : data;
                Array.from(this).forEach(el => {
                    el.setAttribute("data-" + key, dataObj);
                });
                return this;
            }
        },

        //idField(id, value) {
        //    Array.from(this).forEach(el => {
        //        el.setAttribute("data-id-field", id);
        //        el.setAttribute("data-id-field-value", value);
        //    });
        //    return this;
        //},

        /**
         * Remove a class from all elements in the current collection
         * @param  {String} className
         * @return {this}
         */
        removeClass(className) {
            Array.from(this).forEach(el => {
                el.classList.remove(className);
            });

            return this;
        },

        /**
         * Set the value property of all elements in the current
         * collection, or, if no value is specified, get the value
         * of the first element in the collection
         * @param  {mixed} newVal
         * @return {this}
         */
        val(newVal="xyzaustrolopitecustumamaPepexyz") {
            if (newVal == "xyzaustrolopitecustumamaPepexyz") {
                return this[0].value;
            } else {
                Array.from(this).forEach(el => {
                    el.value = newVal;
                });
                return this;
            }
        },

        /**
         * Set the HTML of all elements in the current collection, 
         * or, if no markup is specified, get the HTML of the first 
         * element in the collection
         * @param  {String|undefined} newHtml
         * @return {this}
         */
        html(newHtml = null) {
            if (newHtml == null) {
                return this[0].innerHTML;
            }
            else {
                Array.from(this).forEach(el => {
                    el.innerHTML = newHtml;
                });
                return this;
            }
        },


        empty() {
            Array.from(this).forEach(el => {
                el.innerHTML = null;
            });
            return this;
        },


        /**
         * Set the text of all elements in the current collection, 
         * or, if no markup is specified, get the HTML of the first 
         * element in the collection
         * @param  {String|undefined} newText
         * @return {this}
         */
        text(newText) {
            if (!newText) {
                return this[0].textContent;
            }

            Array.from(this).forEach(el => {
                el.textContent = newText;
            });

            return this;
        },

        ///////////////////////
        // CSS and animation //
        ///////////////////////

        /**
         * Hide all elements in the current collection
         * @return {this}
         */
        hide() {
            Array.from(this).forEach(element => {
                element.style.display = null;

                if (window.getComputedStyle(element).getPropertyValue(PROPERTY.DISPLAY) !== STYLE.HIDE) {
                    element.style.display = STYLE.HIDE;
                }
            });

            return this;
        },

        /**
         * Show all elements in the current collection
         * @return {this}
         */
        show() {
            Array.from(this).forEach(element => {
                element.style.display = null;

                if (window.getComputedStyle(element).getPropertyValue(PROPERTY.DISPLAY) === STYLE.HIDE) {
                    element.style.display = STYLE.SHOW;
                }
            });
            return this;
        },

        /**
         * Set the CSS of the elements in the current collection
         * by either specifying the CSS property and value, or
         * an object containing the style declarations
         * @param  {String|object} style
         * @param  {mixed} value
         * @return {this}
         */
        css(style, value) {
            const currentStyle = {}

            if (typeof style === TYPE.STRING) {

                if (!value) {
                    return this[0] &&
                        window
                            .getComputedStyle(this[0])
                            .getPropertyValue(style);
                }

                currentStyle[style] = value;
            } else {
                Object.assign(currentStyle, style);
            }

            Array.from(this).forEach(element => {
                Object.assign(element.style, currentStyle);
            });

            return this;
        },

        /**
         * Fade the elements in the current collection in; optionally
         * takes the fade duration and a callback that gets executed
         * on each element after the animation finished
         * @param  {Number|undefined} duration
         * @param  {Function|undefined} callback
         * @return {this}
         */
        fadeIn(duration, callback) {
            Array.from(this).forEach(element => {
                fade(element, 0, 1, duration || DURATION.DEFAULT, callback);
            });

            return this;
        },

        /**
         * Fade the elements in the current collection out; optionally
         * takes the fade duration and a callback that gets executed
         * on each element after the animation finished
         * @param  {Number|undefined} duration
         * @param  {Function|undefined} callback
         * @return {this}
         */
        fadeOut(duration, callback) {
            Array.from(this).forEach(element => {
                fade(element, 1, 0, duration || DURATION.DEFAULT, callback);
            });

            return this;
        },

        ////////////
        // Events //
        ////////////

        /**
         * Bind event listeners to all elements in the current collection,
         * optionally delegated to a target element specified as 2nd argument
         * @param  {String} type
         * @param  {Function|String} target
         * @param  {Function|undefined} callback
         * @return {this}
         */
        //  on(type, data, target, callback) {
        on(type, data, callback, target = null) {
            if (typeof data === "function") {
                callback = data;
                //callback = data.bind(undefined, null);
                data = null;
            }

            //else {
            //    callback = callback.bind(undefined, data);
            //}
            //if (typeof data === "object") { callback = data; }

            //let length = arguments.length;
            //if (length === 2) {
            //    target = data;
            //    data = null;
            //} else if (type === 3) {
            //    if (data.tagName) {
            //        target = data;
            //    } else {

            //    }
            //}
            //const handler = callback;
            //const handler = callback
            //    ? function(event) {
            //        if (event.target.matches(target)) {
            //            if (data === null) {
            //                callback.call(this, event);
            //            } else {
            //                callback.call(this, event, data);
            //            }
            //        }
            //    }
            //    : target;

            Array.from(this).forEach(element => {

                let dataEnd = null;
                let dataCodigo = isNullOrEmpty(element.dataset.codigo) ? null : jsonParse(element.dataset.codigo);
                if (dataCodigo !== null || data !== null) {
                    dataEnd = extend(dataCodigo, data);
                    //callback.bind(undefined, extend(dataCodigo, data));
                }
                //else {
                //  callback = callback.bind(undefined, null);
                //}
                //handler = handler.bind(undefined, data);

                const events = eventMap.get(element) || eventMap.set(element, {}).get(element);


                let arrEvents = type.split(" ");

                for (let x = 0; x < arrEvents.length; x++) {
                    let itemEvent = arrEvents[x];
                    events[itemEvent] = events[itemEvent] || [];
                    events[itemEvent].push(callback);

                    element.addEventListener(itemEvent, callback.bind(element, dataEnd));
                }

                //events[type] = events[type] || [];
                //events[type].push(callback);

                //element.addEventListener(type, callback.bind(element, dataEnd));

                //if (data !== null) {

                //    //var event = new CustomEvent(type, {
                //    //        'detail': {
                //    //            custom_info: 10,
                //    //            custom_property: 20
                //    //        }
                //    //    });
                //    //element.dispatchEvent(event);

                //    element.addEventListener(type, handler.bind({ data: data }));

                //    //let data1 = JsonParse(element.getAttribute("data-codigo"));
                //    //let data2 = extend(data1, data);
                //    //element.dispatchEvent(event);
                //    //element.addEventListener(type, handler)

                //} else {
                //    element.addEventListener(type, handler);
                //}

            });
            return this;
        },




        /**
         * Remove event listeners from the elements in the current
         * collection; if no handler is specified, all listeners of
         * the given type will be removed
         * @param  {String} type
         * @param  {Function|undefined} callback
         * @return {this}
         */
        off(type, callback) {
            Array.from(this).forEach(element => {
                const events = eventMap.get(element);
                const callbacks = events && events[type];

                if (callback) {
                    element.removeEventListener(type, callback);

                    if (callbacks) {
                        events[type] = callbacks.filter(current => current !== callback);
                    }
                } else if (callbacks) {
                    delete events[type];

                    callbacks.forEach(callback => {
                        element.removeEventListener(type, callback);
                    });
                }
            });

            return this;
        },

        ///////////////////
        // Miscellaneous //
        ///////////////////

        /**
         * Execute a funtion on each element in the current collection
         * @param  {Function} fn
         * @return {this}
         */
        each(fn) {
            Array.from(this).forEach(element => {
                fn.call(undefined, element);
            });

            return this;
        }
    }


    //Function               | Live? | Type           | Time Complexity
    //querySelector          |       | Element        |  O(n) - devuelve solo un elemento
    //querySelectorAll       |   N   | NodeList       |  O(n)
    //getElementById         |       | Element        |  O(1) - devuelve solo un elemento
    //getElementsByClassName |   Y   | HTMLCollection |  O(1)
    //getElementsByTagName   |   Y   | HTMLCollection |  O(1)
    //getElementsByName      |   Y   | NodeList       |  O(1)

    /**
     * Create a new collection
     * @param  {String} selector
     * @param  {HTMLElement|undefined} context
     * @return {Object}
     */
    return function createCollection(selector, context) {

        let setSelector = () => {
            if (typeof selector === TYPE.STRING) {
                if ((selector.match(/#/g) || []).length === 1 & !context) {
                    return document.getElementById(selector.substring(1));
                } else {
                    return (context || document).querySelectorAll(selector);
                }
            } else {
                return selector;
            }
        }

        const initial = setSelector();


        //const initial = typeof selector === TYPE.STRING ? (context || document).querySelectorAll(selector) : selector;


        const instance = Object.create(prototype);

        return initial
            ? instance.add(initial)
            : instance;



    }


})()