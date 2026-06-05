(function (xyz, undefined) {
    let ctn = new prefijElementStandart("Candidato");
    let winCandidato;

    xyz.init = () => {
        _(ctn.containerY("BtnCandidatoNuevo")).on("click", xyz.getById);
        xyz.getAll();
    };
    

    xyz.getAll = () => {
        let filter = _(ctn.container).param();
        getV("Eleccion/Candidato/GetAll", { d: filter }).then(d => {
            MzCmd("candidato",
                {
                    ctn: ctn,
                    all: "getAll",
                    view: d,
                    list: [["state", "updateState"], ["delete", "delete"], ["edit", "getById"]]
                });
        });
    };

    xyz.getById = param => {
        let data = extend(_(ctn.container).param(), param);
        getV("Eleccion/Candidato/GetById", { d: data }).then(d => {
            winCandidato = new MzWin(d,
                {
                    id: "CandidatoGetById",
                    //title: "Candidato",
                    //size: mz.sizeModal.full,
                    saveButton: {
                        function: ctn.nameSpace + "insertAndUpdate"
                    },
                    activePlugin: {
                        formList: ["FrmCandidatoGetById"],
                        validateForm: true
                    }
                });
            _("#FrmCandidatoGetById #NUDOCUMENTO").on("keypress", xyz.getByDocumento);

        });
    };

    xyz.insertAndUpdate = () => {
        if (winCandidato.getValidateForm().valid()) {
            let data = toJson("#FrmCandidatoGetById");
            postV("Eleccion/CandidatoApi/" + saveState(data), { d: data, ctn: ctn }).then(item => {
                msgExito();
                xyz.getById(item);
                xyz.getAll();
            });
        }
    };

    xyz.delete = x => {
        postV("Eleccion/CandidatoApi/Delete", { d: x }).then(item => {
            msgExito("Se elimino el registro.");
            xyz.getAll();
        });
    };

    xyz.updateState = x => {
        postV("Eleccion/CandidatoApi/UpdateState", { d: x}).then(item => {
            msgExito();
            xyz.getAll();
        });
    };

    xyz.getByDocumento = (data, e) => {
        
        let code = e.keyCode || e.which;
        if (code === 13) {
            e.preventDefault();
            let TxNombreCompleto = _("#FrmCandidatoGetById #TxNombreCompleto")[0];    
            TxNombreCompleto.value = "";
            let data = _(ctn.container).param();
            data.NUDOCUMENTO = _("#FrmCandidatoGetById #NUDOCUMENTO")[0].value;
            getV("Eleccion/PadronApi/GetByDocumento", { d: data, responseType: mz.ajax.responseType.json }).then(item => {
                TxNombreCompleto.value = trim(item.TXNOMBRE) + " " + trim(item.TXAPELLIDOP) + " " + trim(item.TXAPELLIDOM);
            });
        }
    };

}(window.candidato = window.xyz || {}));