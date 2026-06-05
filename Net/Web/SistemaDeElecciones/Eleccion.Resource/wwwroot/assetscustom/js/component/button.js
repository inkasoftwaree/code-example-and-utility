"use strict";

class MzButton extends HTMLButtonElement {

    #customOption = {}

    #skin = {};

    #defaultOption = {
        contructor: false,
        size: "standart",
        skin: null,
        state: null,
        tooltip: {
            on: null
        },
        value: {
            on: null
        },
        valueProgress: null,
        group: null,
        attrs: {}
    }

    #render() {
        if (this.#customOption.contructor == false) {

            this.#customOption.skin = this.getAttribute("skin"); this.removeAttribute("skin");
            this.#customOption.size = this.getAttribute('size') === null ? this.#customOption.size : this.getAttribute('size'); this.removeAttribute("size");

            this.#customOption.tooltip.on = this.getAttribute("title");
            this.#customOption.value.on = this.innerHTML;
            this.#customOption.state = this.getAttribute("state");

            this.#customOption.group = this.getAttribute("group");
        } 


        this.#skin = mz.button.skin(this.#customOption.skin, this.#customOption.size);
        if (this.#customOption.tooltip.on) { this.#skin.tooltip.on = this.#customOption.tooltip.on; }
        if (this.#customOption.value.on) { this.#skin.value.on = this.#customOption.value.on; }
        if (this.#customOption.valueProgress) { this.#skin.valueProgress = this.#customOption.valueProgress; }
        if (this.#customOption.state) { this.#skin.state = this.#customOption.state; }
        this.#skin.attrs = extend(true, this.#skin.attrs, this.#customOption.attrs, false);


        this.setAttribute("progress", "false");

        if (this.getAttribute("type")) { delete this.#skin.attrs["type"]; }

        this.setAttribute("title", this.#skin.tooltip.on);


        let Me = this; for (let val in this.#skin.attrs) {
            Me.setAttribute(val, this.#skin.attrs[val]);
        }


        this.#skin.css = this.#customOption.group == null ? this.#skin.css = this.#skin.css + " me-2" : this.#skin.css;
        this.setAttribute("class", this.#skin.css);


        this.innerHTML = `<span class="button-label">${mz.button.getIconButton(this.#skin)} ${this.#skin.value.on}</span>
                        <span style="display: none;" class="button-progress">
                            ${this.#skin.valueProgress} <span class="spinner-border spinner-border-sm align-middle ms-2"></span>
                        </span>`;

    }

    static get observedAttributes() {
        return ["progress", "state"];
    }

    //attributeChangedCallback(name, oldValue, newValue) { // 4th W3C parameter = Namespace (not implemented in Browsers)
    //    this.log("attributeChangedCallback", name, oldValue || "null", newValue);
    //}

    constructor(customOption = null) {
        super();
        if (customOption != null) {
            customOption.contructor = true;

            //defaultOption.size = this.#customOption.size === null ? defaultOption.size : this.#customOption.size;
            //defaultOption.skin = this.#customOption.skin;

            //defaultOption.tooltip.on = this.#customOption.tooltip;
            //defaultOption.value.on = this.#customOption.value;
            //defaultOption.valueProgress = this.#customOption.valueProgress;
            //defaultOption.attrs = this.#customOption.attrs;

        } 
        this.#customOption = extend(true, this.#defaultOption, customOption, false);
    }


    connectedCallback() {
        this.#render();

    }

    disconnectedCallback() { }

    start() {
        this.setAttribute("progress", "true");
    }

    end() {
        this.setAttribute("progress", "false");
    }

    on() {
        this.setAttribute("state", "on");
    }

    off() {
        this.setAttribute("state", "off");
    }


    attributeChangedCallback(attr, oldVal, newVal) {
        if (attr === "progress") {
            if (oldVal == null) return false;
            if (newVal === "true") {
                this.querySelector("span[class='button-label']").style.display = "none";
                this.querySelector("span[class='button-progress']").style.display = "inline-block";
                this.setAttribute("disabled", "disabled");
            } else if (newVal === "false") {
                this.querySelector("span[class='button-label']").style.display = null;
                this.querySelector("span[class='button-progress']").style.display = "none";
                this.removeAttribute("disabled");
            }
        } else if (attr === "state") {
            let i = this.querySelector("i")
            if (!i) { this.#defaultOption.state = newVal; return false; }
            if (newVal === "on") {
                i.classList.remove("fa-toggle-off"); i.classList.remove("text-secondary");
                i.classList.add("fa-toggle-on");
                i.classList.add("text-primary");
            } else if (newVal === "off") {
                i.classList.remove("fa-toggle-on"); i.classList.remove("text-primary");
                i.classList.add("fa-toggle-off");
                i.classList.add("text-secondary");
            }
        }
    }

}

//'beforebegin': Before the element itself.
//'afterbegin': Just inside the element, before its first child.
//'beforeend': Just inside the element, after its last child.
//'afterend': After the element itself.
class MzMenu extends HTMLDivElement {
    #skin = {};
    #render() {
        //this.setAttribute("class", "dropdown");
        this.setAttribute("class", "btn-group");
        let nameSpace = this.getAttribute("data-mz-nmspc"); this.removeAttribute("data-mz-nmspc");

        let size = this.getAttribute("size");
        if (size == "iconSmall") {
            size = "w-30px h-30px";
        } else {
            size = "";
        }

        let ul = this.querySelector("ul");
        let lis = this.querySelectorAll("li");

        this.insertAdjacentHTML("afterbegin", `<button class="btn btn-sm btn-icon btn-light-primary btn-active-primary ${size} dropdown-toggle" type="button" data-bs-toggle="dropdown" aria-haspopup="true" aria-expanded="false"></button>`);

        Array.from(lis).forEach(element => {
            let config = {};
            let skin = element.getAttribute("skin"); element.removeAttribute("skin");
            if (skin === "title") {
                element.innerHTML = `<h6 class="dropdown-header">${element.innerHTML}</h6>`;
            }
            else if (skin === "separator") {
                element.innerHTML = `<hr class="dropdown-divider">`;
            }
            else {
                let a = element.firstElementChild;

                config.nameSpace = a.getAttribute("data-mz-nmspc"); if (config.command != null) { a.removeAttribute("data-mz-nmspc"); }
                config.command = a.getAttribute("data-mz-cmd"); if (config.command != null) { a.removeAttribute("data-mz-cmd"); }

                //config.skin = mz.button.skin(skin, "small");
                this.#skin = mz.button.skin(skin, "icon", true);

                //let skin = mapSkinButton.get(config.skin);
                //let size = mz.button.size[config.size];

                if (config.nameSpace == null) {
                    config.command =
                        config.command !== null ?
                            (config.command + '-' + nameSpace)
                            : this.#skin.command !== undefined ? (this.#skin.command + '-' + nameSpace)
                                : "";
                } else {
                    config.command =
                        config.command !== null ?
                            (config.command + '-' + config.nameSpace)
                            : this.#skin.command !== undefined ? (this.#skin.command + '-' + config.nameSpace)
                                : "";
                }
                let value = null;
                let tooltip = null;
                if (this.#skin.switch === true) {
                    config.dataCodigo = a.getAttribute("data-codigo");

                    let data = jsonParse(config.dataCodigo);

                    data.IdEstReg = data.IdEstReg == 1 ? 0 : 1;
                    config.dataCodigo = jsonStringify(data);
                    this.#skin.state = data.IdEstReg === 1 ? "on" : "off";
                    //let iconChek = data.IdEstReg === 1 ? config.skin.on : config.skin.off;
                    value = a.innerHTML;

                    if (trim(value) !== "") {
                        value = data.IdEstReg === 1 ? "Si " + value : "No " + value;
                    } else {
                        value = this.#skin.value[this.#skin.state];
                    }

                    tooltip = this.#skin.tooltip[this.#skin.state];
                    //config.skin.icon = iconChek.icon;
                    a.setAttribute("data-codigo", config.dataCodigo);

                    a.setAttribute("title", tooltip);

                } else {
                    value = a.innerHTML;
                    value = trim(value) !== "" ? value : this.#skin.value.on;
                    tooltip = this.#skin.tooltip.on;
                    if (a.getAttribute("title") === null) { a.setAttribute("title", tooltip); }
                }


                a.setAttribute("href", "#");
                a.setAttribute("data-mz-cmd", config.command),
                    a.setAttribute("class", "dropdown-item flex-stack"),
                    a.innerHTML = `${mz.button.getIcon(this.#skin)} ${value}`;

            }

        });
        ul.setAttribute("class", "dropdown-menu");
    }

    constructor() {
        super();
    }

    connectedCallback() {
        this.#render();
    }

    disconnectedCallback() { }

}

window.customElements.define("mz-button", MzButton, {
    extends: "button"
});

//window.customElements.define("mz-link", MzLink, {
//    extends: "a"
//});

window.customElements.define("mz-menu", MzMenu, {
    extends: "div"
});
