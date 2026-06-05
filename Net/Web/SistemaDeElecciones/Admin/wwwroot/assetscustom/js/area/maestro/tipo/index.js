"use strict";

(function (xyz, undefined) {
    const ctn = new prefijElementStandart("Tipo");
    let winTipo;

    let filter1 = param => {
        let data = extend(param, toJson(ctn.filterHeader));
        getV('Maestro/Tipo/Title', { d: data }).then(d => {
            if (nvl(d, null) !== null) {
                _(ctn.title).html(d);
                xyz.getAll();
                _(ctn.container).fadeIn();
            } else {
                _(ctn.container).fadeOut();
            }
        });
    };

    let getParam = param => {
        //ContentTipoHijoFilter2
        let filter = extend(toJson(ctn.breadCrumb), toJson(ctn.filter2), param);
        filter.TxInputSearch = _(ctn.containerY("TxInputSearch"))[0].value;
        //let data = {};
        //data.Filter = filter;
        return filter;
    }

    xyz.init = () => {        
        _(ctn.container).hide();
      
        _(ctn.filterHeaderFilter).on("click", filter1);
        _(ctn.filterHeaderReset).on("click", () => {
            _(ctn.filterHeaderY("IDGRUPO"))[0].value = "";
            _(ctn.filter2Y("IdEstReg"))[0].value = "";
            filter1();
        });


        _(ctn.filter2Y("BtnTipoFilter2")).on("click", xyz.getAll);
        _(ctn.filter2Y("BtnTipoFilter2Reset")).on("click", () => {
            _(ctn.filter2Y("IdEstReg"))[0].value = "";            
            xyz.getAll();
        });


        _(ctn.containerY("TxInputSearch")).on("keypress", getAll2);
        _(ctn.containerY("BtnTipoNuevo")).on("click", xyz.getById);

        _(ctn.containerY("BtnTipoExportar")).on("click", downloadFile);
    };



    let downloadFile = () => {
        let data = getParam();
        //let data = toJson(ctn.breadCrumb);
        //let data = extend(_(ctn.tool).param(), toJson(ctn.filterHeader));
        //data.NoTipo = _(ctn.containerY("NoTipo"))[0].value;
        MzDownloadFile("Maestro/Report/TipoRptApi/XlsAll", { d: data, ws: mz.Maestro.api, responseType: mz.ajax.responseType.blob }, "Tipos.xlsx");
    }


    let getAll2 = (data, e) => {
        let code = e.keyCode || e.which;
        if (code === 13) {
            e.preventDefault();
            xyz.getAll();
        }
    };

    xyz.getAll = param => {
        let data = getParam(param);
        //let data = extend(toJson(ctn.breadCrumb), param);
        data.TxInputSearch = _(ctn.containerY("TxInputSearch"))[0].value;
        getV('Maestro/Tipo/GetAll', { d: data}).then(d => {
            MzCmd("tipo", {
                ctn: ctn, all: "getAll", view: d,
                list: [["state", "updateState"], ["default", "updateDefault"], ["delete", "delete"], ["edit", "getById"]]
            });
        });
    };

    xyz.getById = param => {
        let data = extend(toJson(ctn.breadCrumb), param);
        getV('Maestro/Tipo/GetById', { d: data }).then(d => {
            winTipo = new MzWin(d, {
                id: "TipoGetById",
                //title: d.grupo.NoTipo,
                activePlugin: {
                    formList: ["FrmTipoGetById"],
                    validateForm: true
                }
            });
            _("#FrmTipoGetById #BtnTipoSave").on("click", xyz.insertAndUpdate);
           
        });
    };



    xyz.insertAndUpdate = () => {
        if (winTipo.getValidateForm().valid()) {
            let data = toJson("#FrmTipoGetById");
            postV('Maestro/TipoApi/' + saveState(data), { d: data, ctn: ctn }).then(item => {
                msgExito();
                xyz.getById(item);
                xyz.getAll(item);
            });
        }
    };




    xyz.delete = x => {
        postV('Maestro/TipoApi/Delete', { d: x }).then(item => {
            msgExito();
            xyz.getAll();
        });
    };


    xyz.updateState = x => {
        postV('Maestro/TipoApi/UpdateState', { d: x}).then(item => {
            msgExito();
            xyz.getAll();
        });
    };

    xyz.updateDefault = x => {
        postV('Maestro/TipoApi/UpdateDefault', { d: x }).then(item => {
            msgExito();
            xyz.getAll();
        });
    };


}(window.tipo = window.xyz || {}));




