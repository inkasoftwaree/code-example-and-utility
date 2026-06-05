"use strict";

class MzUpload extends HTMLElement {

    #toastEl = undefined;

    #defaultOption = {
        multiple: null,
        preview: "false",
        url: null,
        accept: null,
        required: null,
        endFunction: null,
        removeFunction: null,
        flPersona:"true"
    }

    #config = {};

    #totalProgress = 0.0;
    #totalSize = 0.0;
    #filesToUpload = [];

    #render() {
        let Me = this;
        //this.attachShadow({ mode: "open" });
        let customOption = {
            multiple: this.getAttribute("multiple"),
            preview: this.getAttribute("preview"),
            url: this.getAttribute("url"),
            accept: this.getAttribute("accept"),
            required: this.getAttribute("required"),
            endFunction: this.getAttribute("end-function"),
            removeFunction: this.getAttribute("remove-function"),
            flPersona: this.getAttribute("persona")
        };

        let config = extend(true, this.#defaultOption, customOption);
        if (config.multiple) {


        } else {
            if (config.preview == "true") {
                let ctrl = this.#previewHtml(config);
                let file = ctrl[0];
                file.setAttribute("accept", config.accept);
                if (config.required) { file.setAttribute("required", "required"); }

                let avatar = new KTImageInput(this, config);
                avatar.on("kt.imageinput.change", function (imageInput) {
                    Me.#oneFile(imageInput.options, file).catch(error => {
                        msgPeligro(error);
                    });
                });

                avatar.on("kt.imageinput.cancel", function () {
                    Me.#progressState(0, true);
                    //Me.querySelector("progress").style.display = "none";
                });

                avatar.on("kt.imageinput.remove", function (imageInput) {
                    Me.#progressState(0, true);
                    //Me.querySelector("progress").style.display = "none";
                    if (config.removeFunction) {
                        executeFunctionByName(config.removeFunction, window, file, imageInput.options);
                    }
                });

            } else {
                // return [btnAdd, inputFile, btnFile, btnDelete];
                let ctrl = this.#htmlOne(config.url);
                let btnAdd = ctrl[0];
                let inputFile = ctrl[1];
                let btnFile = ctrl[2];
                let btnDelete = ctrl[3];

                inputFile.setAttribute("accept", config.accept);
                if (config.required) { inputFile.setAttribute("required", "required"); }

                inputFile.onclick = function () {
                    this.value = null;
                };

                inputFile.onchange = function () {
                    Me.#oneFile(config, inputFile);

                    btnDelete.style.display = null;
                    btnFile.style.display = null;
                    btnAdd.style.display = "none";

                    let file = inputFile.files[0];

                    btnFile.setAttribute("href", file.name);
                    btnFile.style.pointerEvents = "none";
                    
                };

                btnDelete.onclick = function () {
                    //if (config.removeFunction) {
                    //    executeFunctionByName(config.removeFunction, window, file, config);
                    //}
                    btnDelete.style.display = "none";
                    btnFile.style.display = "none";
                    btnAdd.style.display = null;
                };

                //
            }
        }
    }



    #reset() {
        postV('UploadApi/Reset', { ws: mz.Seguridad.api, anonymous: true });
    }

    #htmlOne(url = null) {
        let imageInput = this;
        imageInput.classList.add("container");

        let btnAdd = document.createElement("span");
        btnAdd.setAttribute("class", "btn btn-icon btn-outline-success");
        btnAdd.style.cssText += "position:relative;overflow:hidden;";
        btnAdd.insertAdjacentHTML("afterbegin", `<i class="bi bi-paperclip text-dark fs-2x"></i>`);
        let inputFile = document.createElement('input');
        inputFile.setAttribute("type", "file");
        inputFile.style.cssText += "position: absolute; top: 0; right: 0; margin: 0; height: 100%; opacity: 0; filter: alpha(opacity=0); font-size: 200px !important; direction: ltr; cursor: pointer;";
        inputFile.setAttribute("name", "avatar");
        btnAdd.appendChild(inputFile);
        this.appendChild(btnAdd);

        let btnFile = document.createElement("a");
        btnFile.setAttribute("href", trim(url) == "" ? "#" : url);
        btnFile.setAttribute("class", "btn btn-icon btn-outline-info");
        btnFile.setAttribute("target", "_blank");
        btnFile.setAttribute("title", "Ver archivo");
        btnFile.insertAdjacentHTML("afterbegin", `<i class="bi bi-receipt text-dark fs-2x"></i>`);
        
        this.appendChild(btnFile);

        let btnDelete = document.createElement("button");
        btnDelete.setAttribute("type", "button");
        btnDelete.setAttribute("class", "btn btn-icon btn-outline-danger");
        btnDelete.setAttribute("title", "Eliminar archivo");
        btnDelete.insertAdjacentHTML("afterbegin", `<i class="bi bi-trash text-dark fs-2x"></i>`);
        this.appendChild(btnDelete);

        if (url == null || url == "") {
            btnFile.style.display = "none";
            btnDelete.style.display = "none";
        } else {
            btnAdd.style.display = "none";
        }

        return [btnAdd, inputFile, btnFile, btnDelete];

    }

    #previewHtml(config) {
        let imageInput = this;
        imageInput.classList.add("image-input");
        imageInput.classList.add("image-input-outline");

        if (trim(config.url) == "") {
            imageInput.classList.add("image-input-empty");
        }
        //imageInput.classList.add("image-input-" + (trim(url) == "" ? "empty" : "changed"));
        imageInput.setAttribute("data-kt-image-input", "true");
        if (config.flPersona == "true") {
            imageInput.style.backgroundImage = "url(" + mzlocation.getPath() + "assets/media/svg/avatars/blank.svg)";
        } else {
            imageInput.style.backgroundImage = "url(" + mzlocation.getPath() + "assets/media/svg/files/blank-image.svg)";
        }
        

        let imageInputWrapper = document.createElement('div');
        imageInputWrapper.setAttribute("class", "image-input-wrapper w-125px h-125px");
        imageInputWrapper.style.backgroundImage = (trim(config.url) == "" ? "none" : "url(" + config.url + ")");
        this.appendChild(imageInputWrapper);

        let labelInput = document.createElement('label');
        labelInput.setAttribute("class", "btn btn-icon btn-circle btn-color-muted btn-active-color-primary w-25px h-25px bg-body shadow");
        labelInput.setAttribute("data-kt-image-input-action", "change");
        labelInput.setAttribute("data-bs-toggle", "tooltip");
        labelInput.setAttribute("data-bs-dismiss", "click");
        labelInput.setAttribute("title", "Cambiar imagen");
        labelInput.insertAdjacentHTML("afterbegin", `<i class="bi bi-pencil-fill fs-7"></i>`);

        let inputFile = document.createElement('input');
        inputFile.setAttribute("type", "file");
        inputFile.setAttribute("name", "avatar");
        //inputFile.setAttribute("accept", accept);

        let inputhidden = document.createElement('input');
        inputhidden.setAttribute("type", "hidden");
        inputhidden.setAttribute("name", "avatar_remove");

        labelInput.appendChild(inputFile);
        labelInput.appendChild(inputhidden);

        this.appendChild(labelInput);


        let labelCancel = document.createElement('span');
        labelCancel.setAttribute("class", "btn btn-icon btn-circle btn-color-muted btn-active-color-primary w-25px h-25px bg-body shadow");
        labelCancel.setAttribute("data-kt-image-input-action", "cancel");
        labelCancel.setAttribute("data-bs-toggle", "tooltip");
        labelCancel.setAttribute("data-bs-dismiss", "click");
        labelCancel.setAttribute("title", "Cambiar imagen");
        labelCancel.innerHTML = `<i class="bi bi-x fs-2"></i>`;
        this.appendChild(labelCancel)

        let labelRemove = document.createElement('span');
        labelRemove.setAttribute("class", "btn btn-icon btn-circle btn-color-muted btn-active-color-primary w-25px h-25px bg-body shadow");
        labelRemove.setAttribute("data-kt-image-input-action", "remove");
        labelRemove.setAttribute("data-bs-toggle", "tooltip");
        labelRemove.setAttribute("data-bs-dismiss", "click");
        labelRemove.setAttribute("title", "Cambiar imagen");
        labelRemove.innerHTML = `<i class="bi bi-x fs-2"></i>`;
        this.appendChild(labelRemove)


        //let progress = document.createElement('progress');
        //progress.style.display = "none";
        ////progress.style.display = "none;";
        //this.appendChild(progress);
        return [inputFile, labelCancel, labelRemove];
    }


    //#removeProgressTemplate(id) {
    //    if (id === "*") {
    //        _('[id^="uploadProgressFileContent"]').each(target => {
    //            target.parentNode.removeChild(target);
    //            target.remove();
    //        });
    //    } else {
    //        let divProgress = document.getElementById("uploadProgressFileContent" + id);
    //        if (divProgress !== undefined && divProgress !== null) {
    //            divProgress.parentNode.removeChild(divProgress);
    //            divProgress.remove();
    //        }
    //    }
    //}

    //    let divProgressBar = createEl("div", {
    //        class: "progress-bar",
    //        role: "progressbar",
    //        style: "width: 0%;",
    //        "aria-valuenow": "0",
    //        "aria-valuemin": "0",
    //        "aria-valuemax": "100"
    //    });
    //divProgressBar.innerHTML = "0%";

    #progressState(valuenow, flDestroyer = false) {
        if (this.#toastEl == undefined) return;
        //var myToastEl = document.getElementById('myToastEl')
        let toastEl = this.#toastEl;
        if (flDestroyer == false) {
            let progress = toastEl.querySelector(".progress-bar");
            progress.setAttribute("aria-valuenow", valuenow);
            progress.innerHTML = valuenow + "%";
            progress.style.width = valuenow + "%";
        } else {
            let toast = bootstrap.Toast.getInstance(toastEl);
            toast.hide();
            //toast.dispose();
        }
    }


    async #oneFile(config, inputFile) {
        if (inputFile.files.length === 0) {
            return;
        }
        this.#totalProgress = 0.0;
        this.#totalSize = 0.0;
        this.#getFiles(inputFile).then(files => {
            for (let i = 0; i < files.length; i++) {
                let file = files[i];
                if (config.accept.indexOf(file.NoExtension.toLowerCase()) !== -1) {
                    this.#toastEl = showMsgProgress();
                    //this.#progressInit();
                    //containerDiv.parentNode.insertBefore(upload.progressTemplate(file.Id), containerDiv.nextSibling);
                    this.#splitFile(file).then(file => {
                        executeFunctionByName(config.endFunction, window, file, { NoArchivo: file.noArchivo, NoExtension: file.noExtension });
                        msgExito("Se cargo al servidor, pero falta grabar.");
                    }).finally(() => {
                        this.#progressState(0, true);
                        //this.#toast.hide();
                        //this.#toast.dispose()
                        //this.querySelector("progress").style.display = "none";
                    }).catch(function (reason) {
                        this.#progressState(0, true);
                    });
                } else {
                    msgAdvertencia("El formato del archivo No es valido.");
                }
            }
        });
    }

    async #getFiles(inputFile) {
        let files = [];
        for (let x = 0; x < inputFile.files.length; x++) {
            let file = await getV("UploadApi/GetByAttributeArchivo", {
                anonymous: true,
                d: { NoRutaCompleta: inputFile.files[x].name },
                ws: mz.Seguridad.api,
                responseType: mz.ajax.responseType.json
            });

            let archivo = {
                file: inputFile.files[x],
                NoPrefijoArchivo: file.NoPrefijoArchivo,
                NuTamano: inputFile.files[x].size,
                NoArchivo: file.NoArchivo,
                NoExtension: file.NoExtension,
                NoRutaCompleta: file.NoRutaCompleta,
                NoArchivoConExtension: function () {
                    return this.NoPrefijoArchivo + this.NoArchivo + '.' + this.NoExtension;
                },
                Id: x + 1
            };
            files.push(archivo);
        }
        return new Promise(function (resolve) {
            resolve(files);
        });
    }

    async #splitFile(targetFile) {
        let Me = this;
        let promises = [];
        let fileChunkList = [];
        let file = targetFile.file;
        let maxFileSizeMb = .05;
        let readBufferSize = 1024;
        let bufferChunkSize = maxFileSizeMb * (readBufferSize * readBufferSize);
        let fileStreamPos = 0;
        let endPos = bufferChunkSize;
        let size = file.size;
        while (fileStreamPos < size) {
            fileChunkList.push(file.slice(fileStreamPos, endPos));
            fileStreamPos = endPos; // jump by the amount read
            endPos = fileStreamPos + bufferChunkSize; // set next chunk length
        }
        // get total number of "files" we will be sending
        let totalParts = fileChunkList.length;
        let partCount = 0;
        //let Progress = 0;
        // loop through, pulling the first item from the array each time and sending it
        //let chunk = null;
        let chunk = null;
        while (chunk = fileChunkList.shift()) {
            partCount++;
            let promise = new Promise((resolve, reject) => {
                // file name convention
                let filePartName = targetFile.NoArchivoConExtension() + ".part_" + partCount + "." + totalParts;
                // send the file
                Me.#fileChunk(chunk, filePartName, targetFile.Id).then(state => {
                    this.#progressState(state.percentage);                   
                    resolve(state);
                }).catch(error => {
                    throw new Error(error);
                });
            });
            promises.push(promise);
        }

        const files = await Promise.all(promises);

        let fileComplete = files.find(element => element.complete === true);
        return new Promise((resolve) => {
            resolve(fileComplete);
        });
    };


    async #fileChunk(chunk, filePartName, id) {
        let fd = new FormData();
        fd.append('file', chunk, filePartName);
        //FD.append(upload.prefij, upload.parameter);e4r4

        let result = await postV('UploadApi/Carga', { d: fd, ws: mz.Seguridad.api, anonymous: true, formData: true });

        let stringLength = filePartName.length;
        let indexOfLastPart = filePartName.lastIndexOf(".part_");
        let lastPart = filePartName.substr(indexOfLastPart, stringLength - indexOfLastPart);
        let parts = lastPart.split('_');
        let chuncksCount = parts[1].split('.');
        let chunkNumber = chuncksCount[0];// Number current the part
        let chunksTotal = chuncksCount[1];// Number total the parts

        return new Promise(function (resolve) {
            let state = {
                id: id,
                complete: result.success,
                noArchivo: result.noArchivo,
                noExtension: result.noExtension,
                percentage: ((chunkNumber / chunksTotal) * 100) - 1
            }
            resolve(state);
        });
    }

    static get observedAttributes() {
        return ["state-progress"];
    }

    constructor() {
        super();



    }

    connectedCallback() {
        this.#render();
    }



}



if (!customElements.get("mz-upload")) {
    window.customElements.define("mz-upload", MzUpload);
}