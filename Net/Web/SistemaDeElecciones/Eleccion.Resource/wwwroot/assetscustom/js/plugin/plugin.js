"use strict";


/**
   * Populate html select data UBIGEO in a Form
   * @param   {string} selectorForm selector form
   */
var MzUbigeo = selectForm => {
    let defaultOptions = {
        idDepartamento: "CoDepartamento",
        idProvincia: "CoProvincia",
        idDistrito: "CoDistrito",
        form: null
    };

    let construct = () => {
        defaultOptions.form = _(selectForm)[0];
        _("#" + defaultOptions.idDepartamento, defaultOptions.form).on("change", defaultOptions, getAllProvincia);
        _("#" + defaultOptions.idProvincia, defaultOptions.form).on("change", defaultOptions, getAllDistrito);
    }

    let getAllProvincia = (config, event) => {
        let coProvincia = _("#" + config.idProvincia, config.form).html("<option value=''>Provincia..</option>")[0];
        _("#" + config.idDistrito, config.form).html("<option value=''>Distrito..</option>");
        let data = { CoDepartamento: _("#" + config.idDepartamento, config.form)[0].value }
        getV('UbigeoApi/GetAllProvincia', { d: data, ws: mz.Maestro.api, responseType: mz.ajax.responseType.json }).then(result => {
            result.forEach(item => {
                coProvincia.appendChild(new Option(item.NoProvincia, item.CoProvincia));
            });
        });
    }

    let getAllDistrito = (config, event) => {
        let coDistrito = _("#" + config.idDistrito, config.form).html("<option value=''>Distrito..</option>")[0];
        let data = { CoDepartamento: _("#" + config.idDepartamento, config.form)[0].value, CoProvincia: _("#" + config.idProvincia, config.form)[0].value }
        getV('UbigeoApi/GetAllDistrito', { d: data, ws: mz.Maestro.api, responseType: mz.ajax.responseType.json }).then(result => {
            result.forEach(item => {
                coDistrito.appendChild(new Option(item.NoDistrito, item.CoDistrito));
            });
        });
    }

    construct();
};


/**
* Restricts length character the Input[text,tel,email] and TextArea into Form
* @param   {string} selector select form
*/
var MzLengthText = selector => {
    let container = _(selector)[0];
    _("input[type=text], input[type=tel], input[type=email], textarea", container).each(target => {
        let spanCounter = createEl("span",
            {
                id: target.id + "CounterChar",
                class: "length-text length-text-hide"
            });
        target.parentNode.insertBefore(spanCounter, target.nextSibling);
        if (!target.hasAttribute("maxlength")) {
            target.setAttribute("maxlength", "100");
        }
    }).on("input", (data, event) => {
        let qtMax = toInt(event.target.getAttribute("maxlength"));
        let parent = event.target.parentNode;
        let qtMiddle = qtMax / 2;
        let qtNow = event.target.value.length;
        let counterChar = parent.querySelector("#" + event.target.id + "CounterChar");
        if (qtNow >= qtMiddle) {
            counterChar.classList.remove("length-text-hide");
            if (!counterChar.hasAttribute("length-text-visible")) {
                counterChar.classList.add("length-text-visible");
            }
            counterChar.innerHTML = qtMax - qtNow;
        } else {
            counterChar.classList.remove("length-text-visible");
            if (!counterChar.hasAttribute("length-text-hide")) {
                counterChar.classList.add("length-text-hide");
            }
        }
    });
};

/**
   * Restricts character stranger the Input[text,tel,email] and TextArea into Form
   * @param   {string} selector select form
   */
var MzAlphaNumeric = selector => {
    // Controla Unicode CHARACTER permitidos y no permitidos
    // https://www.w3schools.com/jsref/tryit.asp?filename=tryjsref_event_key_keycode
    let container = _(selector)[0];
    _("input[type=text], input[type=tel], input[type=email], textarea", container).on("keydown", (data, event) => {
        //let key = event.keyCode;
        let key = event.key;

        let notCharacter = [
            "'",
            ">",
            "<"
        ];

        if (notCharacter.indexOf(key) > -1) {
            event.preventDefault();
            return false;
        }
        return true;
    });

};

/**
   * Restricts character stranger the Input[text,tel,email] and TextArea into Form
   * @param   {string} selector select form
   */
var MzClearableInput = selector => {
    let container = _(selector)[0];
    _(".clearable", container).on("input click", function (data, event) {
        let input = event.target;
        if (trim(input.value)) {
            input.classList.add("x");
        } else {
            input.classList.remove("x");
        }
    });
    _(".clearable", container).on("mousemove", (data, event) => {
        let input = event.target;
        if (input.offsetWidth - 18 < event.clientX - input.getBoundingClientRect().left) {
            input.classList.add("onX");
        }
    });
    //touchstart
    _(".clearable", container).on("touchstart click", (data, event) => {
        event.preventDefault();
        let input = event.target;
        if (input.offsetWidth - 18 < event.clientX - input.getBoundingClientRect().left) {
            input.classList.remove("onX");
            input.classList.remove("x");
            _(input).dataM("value-field", null);
            input.value = null;
           
        }
    });

};


/**
 * Populate content html data into div and assing command for html button or html anchor the self
 * @param   {string} nameSpace name space for command
 * @param   {object} config config content html
 */
var mzInject = (customOptions) => {
    debugger
    let defaultOptions = {
        container: null,
        table: null,
        all: null,
        view: null
        //spaces: [
        //    {
        //        name: null,
        //        list: [["state", null], ["delete", null], ["edit", null]]
        //    }
        //]
    };

    /*Al ser class no lo toma como propiedad, por eso se asigna manualmente*/
    if (customOptions.ctn) {
        customOptions.container = customOptions.ctn.all;
        customOptions.table = customOptions.ctn.table;
        delete customOptions.ctn;
    }
    let config = extend(true, defaultOptions, customOptions, false);

    config.container = config.container.substring(0, 1) === "#" ? config.container : "#" + config.container;
    let container = _(config.container)[0];
    _(container).html(config.view);
    MzPageGrid({ table: config.table, all: config.all });
    let maxSpace = config.spaces.length;
    for (let i = 0; i < maxSpace; i++) {
        let space = config.spaces[i];
        //let item = configBody[i];
        let maxFunction = space.list.length;
        for (let j = 0; j < maxFunction; j++) {
            let item = space.list[j];// .spaces[i];
            let command = item[0];
            let func = item[1];

            _('[data-mz-cmd="' + command + '-' + space.name + '"]', container).each(target => {
                let title = target.getAttribute("title");
                let data = jsonParse(target.getAttribute("data-codigo"));
                if (command === "state" || command === "delete") {
                    target.onclick = () => {
                        Swal.fire({
                            title: title,
                            text: command === "state" ? "Cambiar estado del registro" : "¿Esta seguro de eliminar el registro?",
                            icon: "question",
                            showCancelButton: true,
                            confirmButtonText: "Si",
                            cancelButtonText: "Cancelar",
                            reverseButtons: true
                        }).then(result => {
                            if (result.value) {
                                func.call(target, data);
                                //target.addEventListener("click", func.bind(target, data));
                            } else if (result.dismiss === "cancel") { }
                        });
                    }
                } else {
                    target.addEventListener("click", func.bind(target, data));
                    //target.addEventListener("click", stringToFunction(item.nameSpace + '.' + item.function, window).bind(target, data));
                }
            });
        }
    }
};

/**
 * Populate content html data into div and assing command for html button or html anchor the self
 * @param   {string} nameSpace name space for command
 * @param   {object} config config content html
 */
var MzCmd = (nameSpace, customOptions) => {
    let defaultOptions = {
        container: null,
        table: null,
        all: "getAll",
        view: null,
        list: [["state", "updateState"], ["delete", "delete"], ["edit", "getById"]],
        preview: []
    };

    /*Al ser class no lo toma como propiedad, por eso se asigna manualmente*/
    if (customOptions.ctn) {
        customOptions.container = customOptions.ctn.all;
        customOptions.table = customOptions.ctn.table;
        delete customOptions.ctn;
    }
    let config = extend(true, defaultOptions, customOptions, false);

    config.container = config.container.substring(0, 1) === "#" ? config.container : "#" + config.container;
    let container = _(config.container)[0];
    _(container).html(config.view);
    let configHead = [];
    let configBody = [];
    let array = Array.from(nameSpace.split(","));
    array.forEach(name => {
        let conf = {
            container: config.container,
            nameSpace: name
        };
        configHead.push(conf);
    });

    let flFirstTable = false;
    configHead.forEach(itemHead => {
        if (config.table !== undefined && config.table !== null && flFirstTable === false) {
            MzPageTable({ table: config.table, all: itemHead.nameSpace + "." + config.all });
            flFirstTable = true;
        }
        config.list.forEach(funcArray => {
            let conf = {
                container: itemHead.container,
                nameSpace: itemHead.nameSpace,
                command: funcArray[0],
                function: funcArray[1]
            };
            configBody.push(conf);
        });
    });

    for (var i = 0; i < configBody.length; i++) {
        let item = configBody[i];
        _('[data-mz-cmd="' + item.command + '-' + item.nameSpace + '"]', container).each(target => {
            let title = target.getAttribute("title");
            let data = jsonParse(target.getAttribute("data-codigo"));
            if (item.command === "state" || item.command === "delete") {
                target.onclick = () => {
                    Swal.fire({
                        title: title,
                        text: item.command === "state" ? "Cambiar estado del registro" : "¿Esta seguro de eliminar el registro?",
                        icon: "question",
                        showCancelButton: true,
                        confirmButtonText: "Si",
                        cancelButtonText: "Cancelar",
                        reverseButtons: true
                    }).then(result => {
                        if (result.value) {
                            executeFunctionByName(item.nameSpace + "." + item.function, window, target, data);
                        } else if (result.dismiss === "cancel") { }
                    });
                }
            } else {
                target.addEventListener("click", stringToFunction(item.nameSpace + '.' + item.function, window).bind(target, data));
                //target.onclick = () => {
                //    executeFunctionByName(item.nameSpace + '.' + item.function, window, target, data);
                //}
            }
        });
    }
    //config.container
    if (config.preview.length > 0) {
        let preview = config.preview;
        //_('[data-mz-preview="' + cmdPreview + '"]', container).each(target => {
        //    let data = target.getAttribute("data-mz-content");
        //    msgInformacion(data);
        //});

        for (let j = 0; j < preview.length; j++) {
            let cmdPreview = preview[j];

            _('[data-mz-preview="' + cmdPreview + '"]', container).each(target => {
                target.onclick = () => {
                    let data = target.getAttribute("data-mz-content");
                    msgInformacion(data);
                    return false;
                }
            });

            //var popoverTriggerList = [].slice.call(container.querySelectorAll('[data-mz-preview="' + cmdPreview + '"]'));
            //var popoverList = popoverTriggerList.map(function (popoverTriggerEl) {
            //    return new bootstrap.Popover(popoverTriggerEl)
            //});
        }
    }



};

/**
 * Populate content html data into div and assing command for html button or html anchor the self
 * @param   {string} nameSpace name space for command
 * @param   {object} config config content html
 */
var MzCmdOnly = (nameSpace, config) => {
    config.container = config.container.substring(0, 1) === "#" ? config.container : "#" + config.container;
    let configHead = [];
    let configBody = [];
    let array = Array.from(nameSpace.split(","));
    array.forEach(name => {
        let conf = {
            container: config.container,
            nameSpace: name
        };
        configHead.push(conf);
    });

    configHead.forEach(itemHead => {
        config.list.forEach(funcArray => {
            let conf = {
                container: itemHead.container,
                nameSpace: itemHead.nameSpace,
                command: funcArray[0],
                function: funcArray[1]
            };
            configBody.push(conf);
        });
    });

    for (var i = 0; i < configBody.length; i++) {
        let item = configBody[i];
        let container = _(item.container)[0];

        _('[data-mz-cmd="' + item.command + '-' + item.nameSpace + '"]', container).each(target => {
            let title = target.getAttribute("title");
            let data = jsonParse(target.getAttribute("data-codigo"));
            if (item.command === "state" || item.command === "delete") {
                target.onclick = () => {
                    Swal.fire({
                        title: title,
                        text: item.command === "state" ? "Cambiar estado del registro" : "¿Esta seguro de eliminar el registro?",
                        icon: "question",
                        showCancelButton: true,
                        confirmButtonText: "Si",
                        cancelButtonText: "Cancelar",
                        reverseButtons: true
                    }).then(result => {
                        if (result.value) {
                            executeFunctionByName(item.nameSpace + "." + item.function, window, target, data);
                        } else if (result.dismiss === "cancel") { }
                    });
                }
            } else {
                target.addEventListener("click", stringToFunction(item.nameSpace + '.' + item.function, window).bind(target, data));
                //target.onclick = () => {
                //    executeFunctionByName(item.nameSpace + '.' + item.function, window, target, data);
                //}
            }
        });
    }
};

/**
* Assing command for pagination
* @param   {object} customConfig config pagination
*/
var MzPageGrid = customConfig => {
    let defaultConfig = {
        pageIndex: 0,
        //pageSize: 10,
        table: null,
        data: null,
        all: null
    };

    let config = extend(defaultConfig, customConfig);
    let container = _("#PgContainer" + config.table)[0];
    if (!container) { return; }
    let pageSize = _("#PgSize" + config.table)[0];
    _("a", container).each(target => {
        target.onclick = function (event) {
            let data = jsonParse(target.getAttribute("data-codigo"));
            if (data == null) {
                event.preventDefault();
                return;
            }
            if (pageSize) { data.PageSize = toInt(pageSize.value); }
            target.setAttribute('data-codigo', JSON.stringify(data));
            config.all.call(target, data);
            //target.addEventListener("click", config.all.bind(target, data));
            //executeFunctionByName(config.all, window, target, data);
        }
    });

    if (pageSize) {
        pageSize.onchange = () => {
            let data = {
                PageIndex: 0,
                PageSize: toInt(pageSize.value)
            };
            pageSize.setAttribute('data-codigo', JSON.stringify(data));
            config.all.call(data);
            //executeFunctionByName(config.all, window, pageSize, data);
        }
    }
};

/**
* Assing command for pagination
* @param   {object} customConfig config pagination
*/
var MzPageTable = customConfig => {
    let defaultConfig = {
        pageIndex: 0,
        //pageSize: 10,
        table: null,
        data: null,
        all: null
    };

    let config = extend(defaultConfig, customConfig);
    let container = _("#PgContainer" + config.table)[0];
    if (!container) { return; }
    let pageSize = _("#PgSize" + config.table)[0];
    _("a", container).each(target => {
        target.onclick = function (event) {
            let data = jsonParse(target.getAttribute("data-codigo"));
            if (data == null) {
                event.preventDefault();
                return;
            }
            if (pageSize) { data.PageSize = toInt(pageSize.value); }
            target.setAttribute('data-codigo', JSON.stringify(data));
            executeFunctionByName(config.all, window, target, data);
        }
    });

    if (pageSize) {
        pageSize.onchange = () => {
            let data = {
                PageIndex: 0,
                PageSize: toInt(pageSize.value)
            };
            pageSize.setAttribute('data-codigo', JSON.stringify(data));
            executeFunctionByName(config.all, window, pageSize, data);
        }
    }
};

var MzDownloadFile = (url, config, nameFile) => {

    getV(url, config).then(file => {
        //let file = json.file;
        //let blob = b64toBlob(file.fileContents, file.contentType);
        //let blob = b64toBlob(file, file.type);
        let urlBlob = window.URL.createObjectURL(file);
        let a = document.createElement('a');
        a.style.display = 'none';
        a.href = urlBlob;
        a.download = nameFile;
        document.body.appendChild(a);
        a.click();
        window.URL.revokeObjectURL(urlBlob);
    });

    //$('#DivPredioConsumoIndex button[data-toggle="edit-boleta-predioconsumo"]').unbind("click").on('click', { ws: Mz.Condominio.api, url: 'Reporte/BoletaXlsApi/GetBoletaByPredio' }, Mz.downloadFile);



    let b64toBlob = function (b64Data, contentType = '', sliceSize = 512) {
        const byteCharacters = atob(b64Data);
        const byteArrays = [];

        for (let offset = 0; offset < byteCharacters.length; offset += sliceSize) {
            const slice = byteCharacters.slice(offset, offset + sliceSize);

            const byteNumbers = new Array(slice.length);
            for (let i = 0; i < slice.length; i++) {
                byteNumbers[i] = slice.charCodeAt(i);
            }

            const byteArray = new Uint8Array(byteNumbers);
            byteArrays.push(byteArray);
        }

        const blob = new Blob(byteArrays, { type: contentType });
        return blob;
    };
};

/**
* Return value remove space char value
* @param   {string} text for evaluate
* @returns {string}
*/
var MzTree = function () {
    let tree = document.querySelectorAll('ul.treex a:not(:last-child)');
    for (let i = 0; i < tree.length; i++) {
        tree[i].addEventListener('click', function (e) {
            let parent = e.target.parentElement;
            let classList = parent.classList;
            if (classList.contains("open")) {
                classList.remove('open');
                var opensubs = parent.querySelectorAll(':scope .open');
                for (let j = 0; j < opensubs.length; ji++) {
                    opensubs[j].classList.remove('open');
                }
            } else {
                classList.add('open');
            }
        });
    }
};


/**
* Create modal window dinamycal
* @param   {object} data content html window
* @param   {object} clientConfig config the window
*/
function MzWin(data, customOptions) {

    let the = this;
    let theValidateForm;
    let theSearchArea;
    let theSearchCargo;
    let theModal;

    let defaultOptions = {
        id: '1',
        hasHeader: true,
        hasFooter: true,
        size: mz.sizeModal.default,
        title: null,
        button: null,
        saveButton: null,/*Despues borrar al completar con todos los demas*/
        dataSet: null,
        activePlugin: {
            formList: [],
            lengthText: true,
            alphaNumeric: true,
            validateForm: false,
            ubigeo: false,
            searchPerson: [],
            searchArea: [],
            searchTipo: [],
            searchCargo: [],
            searchArticulo: [],
            searchMarca: []
            //indexForm: false,
            /* uploadFile: false*/
        }
    };

    let construct = () => {
        let config = extend(true, defaultOptions, customOptions, false);

        let Win = document.getElementById("Win" + config.id);
        if (Win) {
            let modalDisponse = bootstrap.Modal.getInstance(Win);
            if (modalDisponse !== null) {
                modalDisponse.hide();
                modalDisponse.dispose();
            }

            Win.remove();
            let DivModalFondo = document.getElementById("ModalFondo" + config.id);
            if (DivModalFondo !== undefined && DivModalFondo !== null) {
                DivModalFondo.remove();
            }
        }

        let sizeButton = "standart";
        let classSize = '';
        if (config.size === mz.sizeModal.small) {
            classSize = ' modal-sm';
            sizeButton = "small";
        } else if (config.size === mz.sizeModal.lg) {
            classSize = ' modal-lg';
        } else if (config.size === mz.sizeModal.xl) {
            classSize = ' modal-xl';
        } else if (config.size === mz.sizeModal.full) {
            classSize = ' modal-fullscreen';
        }

        let defaultbutton = {
            skin: "save",
            size: sizeButton,
            progress: "true",
            dataSet: null,
            close: false,
            function: null,
            function2: null,
        };

        if (config.button !== null) {
            config.button = extend(true, defaultbutton, config.button, false);
            //config.button = {
            //    skin: "save",
            //    size: sizeButton,
            //    progress: "true",
            //    id: "BtnGraba" + config.id,
            //    //value: config.saveButton.value ? config.saveButton.value:"Graba",
            //    dataSet: config.saveButton.dataSet,
            //    close: config.saveButton.close,

            //    function: config.saveButton.function,
            //    function2: config.saveButton.function2,

            //};
        }

        /*Despues borrar al completar con todos los demas*/
        if (config.saveButton !== null) {
            config.saveButton = {
                skin: "save",
                size: sizeButton,
                progress: "true",
                id: "BtnGraba" + config.id,
                //value: config.saveButton.value ? config.saveButton.value:"Graba",
                dataSet: config.saveButton.dataSet,
                close: config.saveButton.close,

                function: config.saveButton.function,
                function2: config.saveButton.function2,

            };
        }

        let fragment = document.createDocumentFragment();
        Win = createEl("div",
            {
                id: "Win" + config.id,
                name: "Win" + config.id,
                //class: "modal fade",
                class: "modal",
                tabindex: "-1",
                //"data-focus-on": "input:first",
                "aria-hidden": "true",
                "aria-labelledby": "ModalLabelWin" + config.id
            });

        let DivTamano = createEl("div",
            {
                class: "modal-dialog modal-dialog-scrollable modal-dialog-centered" + classSize,
                //role: "document",
                id: "WinTamano" + config.id,
                name: "WinTamano" + config.id,

            });
        let DivModalContent = createEl("div",
            {
                id: "DivModalContent" + config.id,
                name: "DivModalContent" + config.id,
                class: "modal-content border border-dark",
                style: "border-color: black !important; min-height:380px;"
            });



        let DivContenido = createEl("div",
            {
                class: "modal-body",
                //style: "padding: 0px!important;",
                id: "DivContenido" + config.id,
                name: "DivContenido" + config.id,

            });
        //DivContenido.style.backgroundColor = "#fff";

        if (config.hasHeader === true) {
            let textHeader = null;
            let templateHeader = document.createElement("template");
            templateHeader.innerHTML = data;
            let itemHeader = templateHeader.content.querySelector("mz-modal-title");
            if (itemHeader != null) {
                textHeader = itemHeader.innerHTML;
                itemHeader.remove()
                data = templateHeader.innerHTML;
            }


            let DivCabecera = createEl("div",
                {
                    class: "modal-header" + (textHeader != null ? " d-block" : ""),
                    id: "DivCabecera" + config.id,
                    name: "DivCabecera" + config.id
                });

            if (textHeader == null) {
                let BtnCerrarX = createEl("button",
                    {
                        type: "button",
                        id: "BtnCerrarX" + config.id,
                        name: "BtnCerrarX" + config.id,
                        class: "btn-close",
                        "data-bs-dismiss": "modal",
                        "aria-label": "Close"
                    });

                if (config.title !== null) {
                    let H5Titulo = createEl("h5", {
                        class: "modal-title",
                        id: "H5Titulo" + config.id,
                        name: "H5Titulo" + config.id
                    })
                    H5Titulo.innerHTML = config.title
                    DivCabecera.appendChild(H5Titulo);
                }
                DivCabecera.appendChild(BtnCerrarX);
            } else {

                DivCabecera.innerHTML = textHeader;
            }


            DivModalContent.appendChild(DivCabecera);
        }


        DivModalContent.appendChild(DivContenido);
        DivTamano.appendChild(DivModalContent);

        Win.appendChild(DivTamano);

        //document.body.appendChild(Win);

        if (data !== null) {
            DivContenido.innerHTML = data;
        }

        if (config.hasFooter === true) {
            let DivPie = createEl("div",
                {
                    class: "modal-footer",
                    id: "DivPie" + config.id,
                    name: "DivPie" + config.id,
                });

            if (config.saveButton && config.saveButton.function) {
                let Boton = createButton(config.saveButton, nvl(config.dataSet, {}));
                DivPie.append(Boton);
            }

            if (config.button) {
                let Button = createButton(config.button, nvl(config.dataSet, {}));
                DivPie.append(Button);
            }

            let BtnCerrar = new MzButton({ skin: "close", size: sizeButton, attrs: { "data-bs-dismiss": "modal" } });
            DivPie.appendChild(BtnCerrar);

            DivModalContent.appendChild(DivPie);
        }

        fragment.appendChild(Win);

        document.body.appendChild(fragment);

        let myModalEl = document.getElementById("Win" + config.id);
        myModalEl.addEventListener("shown.bs.modal",
            function (event) {
                if (config.activePlugin.formList.length > 0) {
                    let formList = config.activePlugin.formList;
                    for (let i = 0; i < formList.length; i++) {

                        if (config.activePlugin.lengthText === true) {
                            MzLengthText("#" + formList[i]);
                        }
                        if (config.activePlugin.alphaNumeric === true) {
                            MzAlphaNumeric("#" + formList[i]);
                        }
                        if (config.activePlugin.validateForm === true) {
                            theValidateForm = new MzValidateForm("#" + formList[i]);
                        }

                        if (config.activePlugin.ubigeo === true) {
                            MzUbigeo("#" + formList[i]);
                        }

                        let form = _("#" + formList[i])[0];
                        let inputFocus = _("*[autofocus]", form)[0];
                        if (inputFocus) {
                            inputFocus.focus()
                        }
                    }
                }

            });


        let myModal = bootstrap.Modal.getInstance(myModalEl); // Returns a Bootstrap modal instance

        if (myModal === null) {
            myModal = new bootstrap.Modal(myModalEl,
                {
                    backdrop: 'static',
                    keyboard: false
                });
        }
        myModal.show();


        let modalBackdrop = document.querySelectorAll('.modal-backdrop');
        modalBackdrop.forEach(function (item, index) {
            if (item.id === null || item.id === undefined || item.id === "") {
                setTimeout(function () {
                    item.setAttribute("id", "ModalFondo" + config.id);
                });
            }
        });

        //var element = document.querySelector('#kt_modal_3');
        //dragElement(myModalEl);

        theModal = myModal;

    }

    /**
* Create button dinamycal
* @param   {object} config atributes button
* @param   {object} data select form
*/
    let createButton = (config, data = {}) => {
        let dataa = extend(config.dataSet, data, { 'function2': config.function2 });
        let btn = new MzButton({
            skin: config.skin, size: config.size, value: { on: config.value },
            attrs: {
                id: config.id, name: config.id, "data-codigo": JSON.stringify(dataa)
            }
        });
        if (config.close === true) { btn.setAttribute("data-bs-dismiss", "modal"); }

        let functionCreate = null;
        if (typeof config.function === 'function') {
            functionCreate = config.function;
        } else {
            functionCreate = stringToFunction(config.function, window).bind(btn, dataa)
        }

        btn.addEventListener("click", functionCreate);
        return btn;
    };


    /**
* Hide modal window create dinamycal
* @param   {string} formId name window
*/
    the.hide = () => {
        //let myModalE = document.querySelector('#Win' + formId);
        //let myModal = bootstrap.Modal.getOrCreateInstance(myModalE);
        theModal.hide();
        theModal.dispose();
    };

    the.getValidateForm = () => theValidateForm;

    //the.getThe = () => the;

    /* the.getSearchCargo = () => theSearchCargo;*/


    construct();

};



var MzValidateForm = function (selectForm) {

    let the = this;
    let theForm;

    let statusForm = true;

    let construct = () => {
        theForm = typeof selectForm === "string" ? _(selectForm)[0] : selectForm;
        validateOnEntry();
    };

    let setStatus = (field, message, status) => {
        //const errorMessage = field.parentElement.querySelector('.error-message');
        if (status === "success") {
            //if (errorMessage) { errorMessage.innerText = "" }           
            field.classList.remove('invalid');
            field.classList.add('valid');
            field.setCustomValidity("");
        } else if (status === "error") {
            //field.parentElement.querySelector('.error-message').innerText = message;
            field.classList.remove('valid');
            field.classList.add('invalid');
            field.setCustomValidity(message);
            the.statusForm = false;
        }
    }

    let validateFields = field => {
        if (field.value.trim() === "") {
            setStatus(field, `Esta información es necesaria`, "error");
        } else {
            setStatus(field, null, "success");
        }

        if (field.type === "email") {
            const re = /\S+@\S+\.\S+/;
            if (re.test(field.value)) {
                setStatus(field, null, "success");
            } else {
                setStatus(field, "Email invalido", "error");
            }
        }
    }

    let validateOnEntry = () => {
        _("[required]", theForm).each(target => {
            //let spanError = createEl("span", { class: 'error-message' });
            //target.parentNode.insertBefore(spanError, target.nextSibling);
            target.addEventListener('input',
                event => {
                    validateFields(target);
                });
        });
    }



    the.valid = () => {
        the.statusForm = true;
        _("[required]", theForm).each(target => {
            if (isVisible(target)) {
                validateFields(target);
            }
        });
        return the.statusForm;
    };

    let isVisible = el => {
        return !!(el.offsetWidth || el.offsetHeight || el.getClientRects().length);

        //let parent = el.parentNode;
        //let visibleParent = true;
        //let visibleCurrent = true;
        //if (parent) {
        //    let styleParent = window.getComputedStyle(parent);
        //    visibleParent = styleParent.display !== 'none';
        //}

        //let styleCurrent = window.getComputedStyle(el);
        //visibleCurrent = styleCurrent.display !== 'none';
        //return (visibleCurrent && visibleParent);
    };

    construct();

};