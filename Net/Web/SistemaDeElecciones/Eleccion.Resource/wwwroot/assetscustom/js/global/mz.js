"use strict";
var mz = {
    ajax: {
        responseType:
        {
            arraybuffer: "arraybuffer",
            blob: "blob",
            document: "document",
            json: "json",
            text: "text"
            //stream: "ms-stream"
        },
        method:
        {
            post: "POST",
            get: "GET",
            put: "PUT",
            delete: "DELETE"
        },
        enviroment:
        {
            admin: 1,
            web: 2,
        },
        defaultOption: {
            method: "GET",
            local: false,
            cache: false,
            anonymous: false,
            responseType: "text",
            d: {},
            formData: false,
            button: null,
            ws: false,
            cnt: false,
            enviroment: 1
        }
    },

    button: {  
        getIconButton: (obj) => {            
            if (obj.switch == false) {                
                return `<i class="${obj.icon.image.on} ${obj.icon.size}"></i>`;
            } else if (obj.switch == true) {
                if (!obj.state) { obj.state = "off"; }                
                return `<i class="${obj.icon.image[obj.state]} ${obj.icon.color[obj.state]} ${obj.icon.size}"></i>`;
            }
        },
        getIcon: (obj) => {            
            if (obj.switch == false) {                
                return `<i class="${obj.icon.image.on} ${obj.icon.color.on} ${obj.icon.size}"></i>`;
            } else if (obj.switch == true) {
                if (!obj.state) { obj.state = "off"; }
                return `<i class="${obj.icon.image[obj.state]} ${obj.icon.color[obj.state]} ${obj.icon.size}"></i>`;
            }
        },
        skin: function (_skin, _size,  _menu = false) {
            const lang = MzGetLang();
            let theme = jsonParse(jsonStringify(this.theme[_skin]));
            //let target = this.theme[_skin];

            theme.value.on = theme.value.on[lang];
            theme.tooltip.on = theme.tooltip.on[lang];
            if (theme.switch == true) {
                theme.value.off = theme.value.off[lang];
                theme.tooltip.off = theme.tooltip.off[lang];       
            }

            //if (_skin != "check") {
            //    target.value = target.value[lang];
            //    target.tooltip = target.tooltip[lang];
            //} else {
            //    target.on.value = target.on.value[lang];
            //    target.off.value = target.off.value[lang];
            //    target.on.tooltip = target.on.tooltip[lang];
            //    target.off.tooltip = target.off.tooltip[lang];
            //}

            let size = jsonParse(jsonStringify(this.size[_size]));

            //size: {
            //    lg: { btn: "btn-lg", icon: "fs-3x" },
            //    standart: { btn: "", icon: "fs-2qx" },
            //    small: { btn: "btn-sm", icon: "fs-1" }
            //},

            
            //let size = this.size[_size];
            theme.css = theme.css + " " + size.btn;
            theme.icon.size = size.icon;

            //if (_skin == "toggle") {
            //    target.icon.size = size.icon;
            //} else {
            //    target.cssIcon = size.cssIcon;
            //}

            theme.valueProgress = this.valueProgress[lang];

            if (_size == "icon" && _menu ==false) {
                theme.value.on = "";
                theme.value.off = "";
                theme.valueProgress = ".."; 
                delete theme.attrs["accesskey"];
                //this.#config.skin.css = this.#config.skin.css + " btn-icon";
                //size == "icon" ||
                //icon: { css: "btn-icon", cssIcon: "h-20px" }
                //config.skin.cssIcon = config.skin.cssIcon + " me-2";
            } 

            return theme;
        },
        valueProgress: {
            esPe: "Por favor espere...",
            enUs: "Please wait..."
        },
        theme: {
            new: {
                css: "btn btn-light-primary",
                value: {
                    on: {
                        esPe: "Nuevo",
                        enUs: "New"                     
                    }                   
                },
                tooltip: {
                    on: {
                        esPe: "Nuevo registro",
                        enUs: "New registration"
                    }                    
                },
                attrs: { type: "button", accesskey: "N" },
                command: "new",
                switch: false,
                icon: {
                    color: {
                        on: "text-primary"                       
                    },
                    image: {
                        on: "fa-solid fa-plus"
                    }
                }   
            },// "new",
            save: {
                css: "btn btn-primary",
                value: {
                    on: {
                        esPe: "Grabar",
                        enUs: "Save"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Grabar registro",
                        enUs: "Record log"
                    }
                },
                attrs: { type: "button", accesskey: "S" },
                //icon: "Save.svg",
                command: "save",
                switch: false,
                icon: {
                    color: {
                        on: "text-primary"
                    },
                    image: {
                        on: "fa-solid fa-floppy-disk"
                    }
                }
            }, //"save", //public const int Graba = 2;<i class="fa-solid fa-floppy-disk"></i>
            delete: {
                css: "btn btn-danger",
                value: {
                    on: {
                        esPe: "Eliminar",
                        enUs: "Delete"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Eliminar registro",
                        enUs: "Delete Record"
                    }
                },      
                attrs: { type: "button", accesskey: "D" },
                //icon: "Trash.svg",
                command: "delete",
                switch: false,
                icon: {
                    color: {
                        on: "text-danger"
                    },
                    image: {
                        on: "fa-solid fa-trash"
                    }
                }
            }, //"delete", //public const int Elimina = 3;
            edit: {
                css: "btn btn-primary",
                value: {
                    on: {
                        esPe: "Editar",
                        enUs: "Edit"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Editar registro",
                        enUs: "Edit record"
                    }
                },
                attrs: { type: "button", accesskey: "E" },
                //icon: "Edit.svg",
                command: "edit",
                switch: false,
                icon: {
                    color: {
                        on: "text-primary"
                    },
                    image: {
                        on: "fa-solid fa-pencil"
                    }
                }
                //<i class="fa-solid fa-pencil"></i>
            }, //"edit", //public const int Edita = 9;
            close: {
                css: "btn btn-warning",
                value: {
                    on: {
                        esPe: "Salir",
                        enUs: "Close"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Salir",
                        enUs: "Close"
                    }
                },
                attrs: { type: "button", accesskey: "O" },
                //icon: "Sign-out.svg",
                command: "close",
                switch: false,
                icon: {
                    color: {
                        on: "text-warning"
                    },
                    image: {
                        on: "fa-solid fa-xmark"
                    }
                }
            }, //"close", //public const int Salir = 6;
            search: {
                css: "btn btn-light-info",
                value: {
                    on: {
                        esPe: "Buscar",
                        enUs: "Search"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Buscar",
                        enUs: "Search"
                    }
                },     
                attrs: { type: "button", accesskey: "F" },
                //icon: "Search.svg",
                command: "search",
                switch: false,
                icon: {
                    color: {
                        on: "text-info"
                    },
                    image: {
                        on: "fa-brands fa-searchengin"
                    }
                }
                //<i class="fa-brands fa-searchengin"></i>
            }, //"search", //public const int Busca = 4;
            accept: {
                css: "btn btn-light-success",
                value: {
                    on: {
                        esPe: "Aceptar",
                        enUs: "Accept"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Aceptar",
                        enUs: "Accept"
                    }
                },
                attrs: { type: "button", accesskey: "A" },
                //icon: 'Done-circle.svg',
                command: "accept",
                switch: false,
                icon: {
                    color: {
                        on: "text-success"
                    },
                    image: {
                        on: "fa-solid fa-check"
                    }
                }
            }, //"accept", //public const int Reset = 26;<i class="fa-solid fa-check"></i>
            preview: {
                css: "btn btn-outline btn-outline-dashed btn-outline-info btn-active-light-info",
                value: {
                    on: {
                        esPe: "Visualizar",
                        enUs: "Preview"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Visualizar",
                        enUs: "Preview"
                    }
                },
                attrs: { type: "button", accesskey: "P" },
                icon: "Preview.svg",
                command: "preview",
                switch: false,
                icon: {
                    color: {
                        on: "text-info"
                    },
                    image: {
                        on: "fa-solid fa-magnifying-glass"
                    }
                }
                //<i class="fa-solid fa-magnifying-glass"></i>
            }, //"preview", //public const int Reporte = 5;
            print: {
                css: "btn btn-outline btn-outline-dashed btn-outline-primary btn-active-light-primary",
                value: {
                    on: {
                        esPe: "Imprimir",
                        enUs: "Print"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Imprimir",
                        enUs: "Print"
                    }
                },
                attrs: { type: "button", accesskey: "I" },
                //icon: "Printer.svg",
                command: "print",
                switch: false,
                icon: {
                    color: {
                        on: "text-primary"
                    },
                    image: {
                        on: "fa-solid fa-print"
                    }
                }
                //<i class="fa-solid fa-print"></i>
            }, //"
            refresh: {
                css: "btn btn-bg-light btn-active-color-success",
                value: {
                    on: {
                        esPe: "Actualizar",
                        enUs: "Update"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Actualizar",
                        enUs: "Update"
                    }
                },
                attrs: { type: "button", accesskey: "H" },
                //icon: "Repeat.svg",
                command: "refresh",
                switch: false,
                icon: {
                    color: {
                        on: "text-success"
                    },
                    image: {
                        on: "fa-solid fa-arrows-rotate"
                    }
                }
                //<i class="fa-solid fa-arrows-rotate"></i>

            }, //"refresh", //public const int Refresca = 7;
            exec: {
                css: "btn btn-bg-light btn-active-color-muted",
                value: {
                    on: {
                        esPe: "Ejecutar",
                        enUs: "Run"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Ejecutar",
                        enUs: "Run"
                    }
                },
                attrs: { type: "button", accesskey: "X" },
                //icon: "Thunder.svg",
                command: "exec",
                switch: false,
                icon: {
                    color: {
                        on: "text-muted"
                    },
                    image: {
                        on: "fa-solid fa-rotate-exclamation"
                    }
                }
                //<i class="fa-solid fa-rotate-exclamation"></i>
            }, //"exec", //public const int Ejecuta = 8;
            attach: {
                css: "btn btn-outline btn-outline-dashed btn-outline-dark btn-active-light-dark",
                value: {
                    on: {
                        esPe: "Adjuntar",
                        enUs: "Attach"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Adjuntar archivo",
                        enUs: "Attach file"
                    }
                },
                //icon: "Clip.svg",
                command: "attach",
                attrs: { type: "button", accesskey: "H" },
                switch: false,
                icon: {
                    color: {
                        on: "text-dark"
                    },
                    image: {
                        on: "fa-solid fa-paperclip"
                    }
                }
            }, //"attached", //public const int Adjunto = 10;<i class="fa-solid fa-paperclip"></i>
            more: {
                css: "btn btn-bg-light btn-color-success",
                value: {
                    on: {
                        esPe: "Aumentar",
                        enUs: "Increase"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Aumentar",
                        enUs: "Increase"
                    }
                },
                attrs: { type: "button", accesskey: "M" },
                //icon: "Plus.svg",
                command: "more",
                switch: false,
                icon: {
                    color: {
                        on: "text-success"
                    },
                    image: {
                        on: "fa-solid fa-angle-right"
                    }
                }
            }, //"more", //public const int Mas = 11;<i class="fa-solid fa-angle-right"></i>
            less: {
                css: "btn btn-bg-light btn-color-warning",
                value: {
                    on: {
                        esPe: "Disminuir",
                        enUs: "Reduce"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Disminuir",
                        enUs: "Reduce"
                    }
                },
                attrs: { type: "button", accesskey: "L" },
                //icon: "Minus.svg",
                command: "less",
                switch: false,
                icon: {
                    color: {
                        on: "text-warning"
                    },
                    image: {
                        on: "fa-solid fa-angle-left"
                    }
                }
            }, //"less", //public const int Menos = 12;<i class="fa-solid fa-angle-left"></i>
            export: {
                css: "btn btn-outline btn-outline-dashed btn-outline-dark btn-active-light-dark",
                value: {
                    on: {
                        esPe: "Exportar",
                        enUs: "Export"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Exportar registros",
                        enUs: "Export records"
                    }
                },
                attrs: { type: "button", accesskey: "X" },
                //icon: "Export.svg",
                command: "export",
                switch: false,
                icon: {
                    color: {
                        on: "text-dark"
                    },
                    image: {
                        on: "fa-solid fa-download"
                    }
                }
            }, //"export", //public const int Exportar = 13; //Sin Icono <i class="fa-solid fa-download"></i>
            config: {
                css: "btn btn-active-icon-dark btn-active-text-dark",
                value: {
                    on: {
                        esPe: "Configurar",
                        enUs: "Config"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Configurar",
                        enUs: "Config"
                    }
                },
                attrs: { type: "button", accesskey: "G" },
                //icon: "Config.svg",
                command: "config",
                switch: false,
                icon: {
                    color: {
                        on: "text-dark"
                    },
                    image: {
                        on: "fa-solid fa-screwdriver-wrench"
                    }
                }
                //<i class="fa-solid fa-screwdriver-wrench"></i>
            }, 
            transfer: {
                css: "btn btn-bg-light btn-color-dark",
                value: {
                    on: {
                        esPe: "Transferir",
                        enUs: "Transfer"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Transferir",
                        enUs: "Transfer"
                    }
                },
                attrs: { type: "button", accesskey: "T" },
                //icon: "Arrow-from-left.svg",
                command: "transfer",
                switch: false,
                icon: {
                    color: {
                        on: "text-dark"
                    },
                    image: {
                        on: "fa-solid fa-arrow-right-long-to-line"
                    }
                }
            }, //"transfer", //public const int Traspaso = 14; <i class="fa-solid fa-arrow-right-long-to-line"></i>
            select: {
                css: "btn btn-bg-light btn-color-success",
                value: {
                    on: {
                        esPe: "Seleccionar",
                        enUs: "Select"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Seleccionar",
                        enUs: "Select"
                    }
                },
                attrs: { type: "button", accesskey: "L" },
                //icon: "Like.svg",
                command: "select",
                switch: false,
                icon: {
                    color: {
                        on: "text-success"
                    },
                    image: {
                        on: "fa-solid fa-hand-pointer"
                    }
                }
            }, //"select", //public const int Seleccion = 15;
            question: {
                value: {
                    on: {
                        esPe: "Ayuda",
                        enUs: "Help"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Ayuda",
                        enUs: "Help"
                    }
                },
                attrs: { type: "button", accesskey: "Q" },
                command: "question",
                switch: false,
                icon: {
                    color: {
                        on: "text-info"
                    },
                    image: {
                        on: "fa-solid fa-question"
                    }
                }
            }, //"question", //public const int Question = 22;<i class="fa-solid fa-question"></i>
            toggle: {
                css: "btn btn-bg-light",
                value: {
                    on: {
                        esPe: "Mostrar",
                        enUs: "Show"
                        //icon: "Done-circle.svg"
                    },
                    off: {
                        esPe: "Ocultar",
                        enUs: "Hide"
                        //icon: "Stop.svg"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Mostrar",
                        enUs: "Show"
                    },
                    off: {
                        esPe: "Ocultar",
                        enUs: "Hide"
                    }
                },
                attrs: { type: "button" },
                switch: true,
                state:"off",
                icon: {
                    color: {
                        on: "text-primary",
                        off: "text-gray-800",
                    },
                    image: {
                        on: "fa-solid fa-toggle-on",
                        off: "fa-solid fa-toggle-off"
                    }
                }               
            },
            filter: {
                css: "btn btn-light-primary",
                value: {
                    on: {
                        esPe: "Filtro",
                        enUs: "Filter"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Filtrar registros",
                        enUs: "Filter record"
                    }
                },
                attrs: { type: "button", accesskey: "R" },
                //icon: "Filter.svg",
                command: "filter",
                accesskey: "R",
                switch: false,
                icon: {
                    color: {
                        on: "text-primary"
                    },
                    image: {
                        on: "fa-solid fa-filter"
                    }
                }
            }, //"filter", //public const int Filter = 25;<i class="fa-solid fa-filter"></i>
            reset: {
                css: "btn btn-light-warning btn-hover-rotate-end",
                value: {
                    on: {
                        esPe: "Restaurar",
                        enUs: "Restore"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Restaurar",
                        enUs: "Restore"
                    }
                },
                attrs: { type: "button", accesskey: "T" },
                //icon: "Repeat.svg",
                command: "reset",
                switch: false,
                icon: {
                    color: {
                        on: "text-warning"
                    },
                    image: {
                        on: "fa-solid fa-arrow-rotate-left"
                    }
                }
            }, //"reset", //public const int Reset = 26;<i class="fa-solid fa-arrow-rotate-left"></i>
            cancel: {
                css: "btn btn-light-warning",
                value: {
                    on: {
                        esPe: "Cancelar",
                        enUs: "Cancel"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Cancelar",
                        enUs: "Cancel"
                    }
                },
                attrs: { type: "button", accesskey: "X" },
                //icon: "Repeat.svg",
                command: "cancel",
                switch: false,
                icon: {
                    color: {
                        on: "text-warning"
                    },
                    image: {
                        on: "fa-solid fa-ban"
                    }
                }
            },
            display: {
                css: "btn btn-icon-info btn-text-info",
                value: {
                    on: {
                        esPe: "Display",
                        enUs: "Display"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Display",
                        enUs: "Display"
                    }
                },
                attrs: { type: "button", accesskey: "D" },
                //icon: 'Arrow-Dow.svg',
                command: "display",
                 switch: false,
                icon: {
                    color: {
                        on: "text-info"
                    },
                    image: {
                        on: "fa-solid fa-display"
                    }
                }
            }, //"accept", //public const int Reset = 26;<i class="fa-solid fa-display"></i>
            separator: {

            }, //"separator", // public const int Separator = 19;
            link: {

            }, //"link", //public const int Link = 20;
            check: {
                css: "btn btn-bg-light",
                command: "state",
                value: {
                    on: {
                        esPe: "Activo",
                        enUs: "Active"
                         //icon: "Done-circle.svg"
                    },
                    off: {
                        esPe: "Inactivar",
                        enUs: "Inactive"
                         //icon: "Stop.svg"
                    }
                },
                tooltip: {
                    on: {
                        esPe: "Activar registro",
                        enUs: "Active record"
                    },
                    off: {
                        esPe: "Inactivar registro",
                        enUs: "Inactive record"
                    }
                },
                attrs: { type: "button" },
                state: "off",
                switch: true,
                icon: {
                    color: {
                        on: "text-success",
                        off: "text-gray-500",
                    },
                    image: {
                        on: "fa-solid fa-circle-check",
                        off: "fa-solid fa-circle-minus"
                    }
                }     
            }, //"check", //public const int Check = 16;<i class="fa-solid fa-circle-check"></i><i class="fa-solid fa-circle-minus"></i>
            title: {

            }, //"title" //public const int TitleHeader = 27;
        },
        target: {
            blank: "blank",
            self: "self",
            top: "top",

        },
        size: {
            lg: { btn: "btn-lg", icon: "fs-2tx" },
            standart: { btn: "", icon: "fs-2x " },
            small: { btn: "btn-sm", icon: "fs-2" },
            icon: { btn: "btn-icon", icon: "fs-3" },
            iconSmall: { btn: "btn-icon", icon: "fs-3" },
        },
        type: {
            button: "button",
            submit: "submit",
            reset: "reset",
        }

    },

    sizeModal: {
        small: 1,
        default: 2,
        lg: 3,
        xl: 4,
        full: 5
    },
       
    estadoPagina: {
        Ninguno: 0,
        Nuevo: 1,
        Edicion: 2,
        Preliminar: 3,
        Insertar: 4,
        NuevoPrimeraVez: 5,
        EdicionLote: 6,
        Eliminado: 7
    },


    tipo: {
        cargoCandidato : 1,
        motivoTachaLista : 2,
        motivoTachaCandidato : 3
    }


};

(function (xyz) {   
    let _path = null;
    xyz.setPath = path => {
        _path = path;
    };
    xyz.getPath =()=> {
        return _path;
    };


}(window.mzlocation = window.xyz || {}));

