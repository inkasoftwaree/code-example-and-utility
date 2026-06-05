<%@ Control Language="vb" AutoEventWireup="false" CodeBehind="ucBuscarMaterial.ascx.vb"
    Inherits="Biblioteca.ucBuscarMaterial" %>

<script type="text/javascript">
    $(function() {
        $("#chkTIPO_MATERIAL,#chkCODIGO_MATERIAL").bind("click", function() {
            if ($("#chkTIPO_MATERIAL").is(":checked")) {
                $("#cboTIPO_MATERIAL").css("display", "block");
            } else {
                $("#cboTIPO_MATERIAL").css("display", "none");
            }
            if ($("#chkCODIGO_MATERIAL").is(":checked")) {
                $("#txtCODIGO_MATERIAL").css("display", "block");
            } else {
                $("#txtCODIGO_MATERIAL").css("display", "none");
            }
        });
        $(":input[type=text]").alphanumeric({ ichars: "'<>" });
        $("#txtCODIGO_MATERIAL").numeric();
    });

    function pSeleccionarMaterial(ID_MATERIAL) {
        $("#<%=hdnCODIGO.ClientID%>").val(ID_MATERIAL + "X0");
        $("#<%=hdnBANDERA.ClientID%>").val("SELECCIONMATERIAL");
        refresh();
    }
    function pSeleccionarAdquisicion(ID_MATERIAL, ID_ADQUISICION) {
        $("#<%=hdnCODIGO.ClientID%>").val(ID_MATERIAL + "X" + ID_ADQUISICION);
        $("#<%=hdnBANDERA.ClientID%>").val("SELECCIONADQUISICION");
        refresh();
    }
    function pCargaMaterial(FL_BUSCA, ID_CAMPO, FL_INICIO, FL_SIGUIENTE, FL_ANTERIOR, FL_FINAL) {

        $("#divCargando").ajaxStop(function() {
            $("#divCargando").fadeOut(500);
        });
        $("#divCargando").ajaxStart(function() {
            $("#divCargando").css({
                top: 50,
                left: ($(window).width() - $(this).css("width")) / 2
            }).fadeIn(100);
        });

        var ID_TIPO_CONSULTA = $("#<%=hdnTIPO_CONSULTA.ClientID%>").val();
        var flAdquisicion_ = $("#<%=hdnADQUISICION.ClientID%>").val();
        var campoOrden_ = "";
        var nuPagina = 0;
        if (ID_CAMPO == 1) { campoOrden_ = "TX_SIGNATURA_MATERIAL"; nuPagina = parseInt($("#spaPaginaActualMaterial").text()); }
        if (ID_CAMPO == 2) { campoOrden_ = "TX_TITULO_MATERIAL"; nuPagina = parseInt($("#spaPaginaActualMaterial").text()); }
        if (FL_INICIO == true || FL_BUSCA == true) {
            nuPagina = 1;
        }
        if (FL_SIGUIENTE == true) {
            nuPagina = parseInt($("#spaPaginaActualMaterial").text()) + 1;
        }
        if (FL_ANTERIOR == true) {
            nuPagina = parseInt($("#spaPaginaActualMaterial").text()) - 1;
            if (nuPagina < 1) { nuPagina = 1; }
        }
        if (FL_FINAL == true) {
            nuPagina = parseInt($("#spaPaginaFinalMaterial").text());
        }

        var tipoMaterial_ = 0;
        var codigoMaterial_ = 0;
        var opcionBusqueda_ = 0;
        var criterioBusqueda_ = $("#txtBUSCA").val();
        var filasPagina_ = 8;
        if ($("#chkTIPO_MATERIAL").is(":checked")) {
            tipoMaterial_ = $("#cboTIPO_MATERIAL").val();
        }
        if ($("#chkCODIGO_MATERIAL").is(":checked")) {
            codigoMaterial_ = $("#txtCODIGO_MATERIAL").val();
        }
        opcionBusqueda_ = $("#cboOPCION_BUSQUEDA").val();

        var tbl = $('#tblMaterial').get(0);
        $(tbl).empty();
        $.ajaxSetup({ cache: false });
        $(tbl).append("<thead>" +
                            "<tr>" +
                                //"<th>Signatura&nbsp;<a href='#' onclick='pCargaMaterial(false, 1, false, false, false, false);' ><img src=images/sort.png alt=Ordenar /></a></th>" +
                                "<th>Titulo&nbsp;<a href='#' onclick='pCargaMaterial(false, 2, false, false, false, false);' ><img src=images/sort.png alt=Ordenar /></a></th>" +
                                "<th>&nbsp;</th>" +
                               "</tr>" +
                            "</thead>");
        $.getJSON("ConsultasJSON.aspx",
                    { paginaActual: nuPagina, tipoMaterial: tipoMaterial_, codigoMaterial: codigoMaterial_, opcionBusqueda: opcionBusqueda_, name_startsWith: criterioBusqueda_, campoOrden: campoOrden_, filasPagina: filasPagina_, flBusca: FL_BUSCA, flAdquisicion: flAdquisicion_, featureClass: "MATERIAL" },
                    function(data) {
                        if (data.rowcount > 0) {
                            $.each(data.result, function(i, item) {
                                $(tbl).append('<tr>' +
                                        //'<td>' + ((item.TX_SIGNATURA_MATERIAL == undefined) ? '' : item.TX_SIGNATURA_MATERIAL) + '</td>' +
                                        '<td>' + item.TX_TITULO_MATERIAL + '</td>' +
                                        ((ID_TIPO_CONSULTA == 1) ? '<td><a href=# onclick=pSeleccionarMaterial(' + item.ID_MATERIAL + '); class=btnGrilla><img src=images/ok.png alt=Seleccionar /></a></td>' : '<td><a href=# onclick=pCargaAdquisicion(' + item.ID_MATERIAL + ',true,0,false,false,false,false) class=btnGrilla><img src=images/search.png alt=Adquisiciones /></a></td>') +
                                      '</tr>');
                            });
                            if (data.totalPaginas > 1) {
                                $("#divPagerMaterial").css("display", "block");
                                $("#spaPaginaActualMaterial").text(data.paginaActual);
                                $("#spaPaginaFinalMaterial").text(data.totalPaginas);
                                $("#spaCantidadMaterial").text("Se encontrarón " + data.rowcount + " registros");
                            }
                            else {
                                $("#spaPaginaActualMaterial").text(1)
                                $("#spaPaginaFinalMaterial").text(1)
                                $("#divPagerMaterial").css("display", "none")
                            }
                        }
                        else {
                            $(tbl).append('<tr><td colspan=3>No se encontraron Materiales ...</td></tr>');
                            $("#divPagerMaterial").css("display", "none")
                        }
                    });
    }


    function pCargaAdquisicion(ID_MATERIAL_, FL_BUSCA, ID_CAMPO, FL_INICIO, FL_SIGUIENTE, FL_ANTERIOR, FL_FINAL) {

        $("#divAdquisiciones").css({
            top: 50,
            left: ($(window).width() / 2) - 300
        }).fadeIn(200);

        $("#divCargando").ajaxStop(function() {
            $("#divCargando").fadeOut(500);
        });
        $("#divCargando").ajaxStart(function() {
            $("#divCargando").css({
                top: 50,
                left: ($(window).width() - $(this).css("width")) / 2
            }).fadeIn(100);
        });

        var campoOrden_ = "";
        var nuPagina = 0;
        var filasPagina_ = 5;
        if (ID_CAMPO == 1) { campoOrden_ = "NU_ADQUISICION"; nuPagina = parseInt($("#spaPaginaActualAdquisicion").text()); }
        if (ID_CAMPO == 2) { campoOrden_ = "FE_ADQUISICION"; nuPagina = parseInt($("#spaPaginaActualAdquisicion").text()); }
        if (ID_CAMPO == 3) { campoOrden_ = "TX_VOLUMEN"; nuPagina = parseInt($("#spaPaginaActualAdquisicion").text()); }
        if (ID_CAMPO == 4) { campoOrden_ = "TX_PERIODO"; nuPagina = parseInt($("#spaPaginaActualAdquisicion").text()); }
        if (ID_CAMPO == 5) { campoOrden_ = "TX_ANO"; nuPagina = parseInt($("#spaPaginaActualAdquisicion").text()); }
        if (FL_INICIO == true || FL_BUSCA == true) {
            nuPagina = 1;
        }
        if (FL_SIGUIENTE == true) {
            nuPagina = parseInt($("#spaPaginaActualAdquisicion").text()) + 1;
        }
        if (FL_ANTERIOR == true) {
            nuPagina = parseInt($("#spaPaginaActualAdquisicion").text()) - 1;
            if (nuPagina < 1) { nuPagina = 1; }
        }
        if (FL_FINAL == true) {
            nuPagina = parseInt($("#spaPaginaFinalAdquisicion").text());
        }

        var tbl = $("#tblAdquisiciones").get(0);
        $(tbl).empty();
        $.ajaxSetup({ cache: false });
        $(tbl).append("<thead>" +
                            "<tr>" +
                                "<th colspan=6 >Adquisiciones</th>" +
                                "<td style='text-align: right;' ><a href='#' onclick='pOcultarAdquisiciones();' ><img src=images/cancel.png alt=Salir /></a></td>" +
                            "<tr>" +
                            "<tr>" +
                                "<th>Número&nbsp;<a href='#' onclick='pCargaAdquisicion(" + ID_MATERIAL_ + ",false, 1, false, false, false, false);' ><img src=images/sort.png alt=Ordenar /></a></th>" +
                                "<th>Fecha&nbsp;<a href='#' onclick='pCargaAdquisicion(" + ID_MATERIAL_ + ",false, 2, false, false, false, false);' ><img src=images/sort.png alt=Ordenar /></a></th>" +
                                "<th>Volumen&nbsp;<a href='#' onclick='pCargaAdquisicion(" + ID_MATERIAL_ + ",false, 3, false, false, false, false);' ><img src=images/sort.png alt=Ordenar /></a></th>" +
                                "<th>Periodo&nbsp;<a href='#' onclick='pCargaAdquisicion(" + ID_MATERIAL_ + ",false, 4, false, false, false, false);' ><img src=images/sort.png alt=Ordenar /></a></th>" +
                                "<th>Año&nbsp;<a href='#' onclick='pCargaAdquisicion(" + ID_MATERIAL_ + ",false, 5, false, false, false, false);' ><img src=images/sort.png alt=Ordenar /></a></th>" +
                                "<th>Estado</th>" +
                                "<th></th>" +
                            "</tr>" +
                          "</thead>");

        $.getJSON("ConsultasJSON.aspx",
                    { paginaActual: nuPagina, ID_MATERIAL: ID_MATERIAL_, campoOrden: campoOrden_, filasPagina: filasPagina_, flBusca: FL_BUSCA, featureClass: "ADQUISICION" },
                    function(data) {
                        if (data.rowcount > 0) {
                            $.each(data.result, function(i, item) {
                                $(tbl).append('<tr>' +
                                        '<td>' + ((item.NU_ADQUISICION == undefined) ? '' : item.NU_ADQUISICION) + ((item.NU_ADQUISICION_OLD == undefined || item.ID_TIPO_MATERIAL == 3) ? '' : ' (OLD:' + item.NU_ADQUISICION_OLD + ')') + '</td>' +
                                        '<td>' + ((item.FE_ADQUISICION == undefined) ? '' : item.FE_ADQUISICION) + '</td>' +
                                        '<td>' + ((item.TX_VOLUMEN == undefined) ? '' : item.TX_VOLUMEN) + '</td>' +
                                        '<td>' + ((item.TX_PERIODO == undefined) ? '' : item.TX_PERIODO) + '</td>' +
                                        '<td>' + ((item.TX_ANO == undefined) ? '' : item.TX_ANO) + '</td>' +
                                        '<td style=color:Red; >' + fTipoPrestamo(item.ID_TIPO_PRESTAMO) + '</td>' +
                                        '<td>' + fSeleccionAdquisicion(item.ID_TIPO_PRESTAMO, item.ID_MATERIAL, item.ID_ADQUISICION) + '</td>' +
                                      '</tr>');
                            });
                            if (data.totalPaginas > 1) {
                                $("#divPagerAdquisicion").css("display", "block")
                                $("#spaPaginaActualAdquisicion").text(data.paginaActual)
                                $("#spaPaginaFinalAdquisicion").text(data.totalPaginas)
                                $("#spaCantidadAdquisicion").text("Se encontrarón " + data.rowcount + " registros");
                            } else {
                                $("#spaPaginaActualAdquisicion").text(1)
                                $("#spaPaginaFinalAdquisicion").text(1)
                                $("#divPagerAdquisicion").css("display", "none")
                            }
                        }
                        else {
                            $(tbl).append('<tr><td colspan=6>No se encontraron Adquisiciones ...</td></tr>');
                            $("#divPagerAdquisicion").css("display", "none");
                        }
                    });
    }

    function fTipoPrestamo(ID_TIPO_PRESTAMO) {
        if (ID_TIPO_PRESTAMO == 0) { return ""; }
        if (ID_TIPO_PRESTAMO == 1) { return "Prestado"; }
        if (ID_TIPO_PRESTAMO == 2) { return "Reservado"; }
        return "";
    }
    function fSeleccionAdquisicion(ID_TIPO_PRESTAMO, ID_MATERIAL, ID_ADQUISICION) {
        if (ID_TIPO_PRESTAMO == 0 || ID_TIPO_PRESTAMO == undefined) { return "<a href=# onclick=pSeleccionarAdquisicion(" + ID_MATERIAL + "," + ID_ADQUISICION + "); class=btnGrilla><img src=images/ok.png alt=Seleccionar /></a>"; }
        return "";
    }

    function pOcultarAdquisiciones() {
        var tbl2 = $("#tblAdquisiciones").get(0); $(tbl2).empty();
        $("#divAdquisiciones").css("display", "none");
    }
    function pOcultarBusquedaMaterial() {
        var tbl1 = $('#tblMaterial').get(0); $(tbl1).empty();
        var tbl2 = $("#tblAdquisiciones").get(0); $(tbl2).empty();
        $("#chkTIPO_MATERIAL").removeAttr("checked");
        $("#chkCODIGO_MATERIAL").removeAttr("checked");
        $("#cboTIPO_MATERIAL").css("display", "none");
        $("#txtCODIGO_MATERIAL").css("display", "none");
        $("#txtCODIGO_MATERIAL").val("")
        $("#txtBUSCA").val("");
        $("#divPagerMaterial").css("display", "none")
        $("#divPagerAdquisicion").css("display", "none")
        $("#divBuscarMaterial").css("display", "none");

    }

    function pMostrarBusqueda() {
        $("#divBuscarMaterial").css({
            top: 50,
            left: ($(window).width() / 2) - 300
        }).fadeIn(200);
    }	
		
</script>

 <a href="#" title="Buscar Material" onclick="pMostrarBusqueda();" class="btnNormal"><span class="search">&nbsp;</span></a>
<div id="divBuscarMaterial" class="VentanaBuscarMaterial">
    <table summary="Busqueda" class="tblbusca">
        <thead>
            <tr>
                <th colspan="2">
                    Buscar Material
                </th>
                <td style="text-align: right;">
                    <a href="#" onclick="pOcultarBusquedaMaterial();">
                        <img src="images/cancel.png" alt="Salir" /></a>
                </td>
            </tr>
        </thead>
        <tr>
            <th style="width: 200px;">
                <input type="checkbox" id="chkTIPO_MATERIAL" />Tipo de Material
            </th>
            <td>
                <select style="display: none;" id="cboTIPO_MATERIAL">
                    <option value="01">Libro</option>
                    <option value="03">Publicación Periodica</option>
                </select>
            </td>
            <td rowspan="3">
                <a href="#" id="btnBusca" onclick="pCargaMaterial(true,0,false,false,false,false);"
                    class="btnNormal"><span class="search">Buscar</span></a>
            </td>
        </tr>
        <tr>
            <th style="width: 200px">
                <input type="checkbox" id="chkCODIGO_MATERIAL" />Codigo Material
            </th>
            <td>
                <input type="text" id="txtCODIGO_MATERIAL" maxlength="6" formato="numero" style="width: 50px; display: none;" />
            </td>
        </tr>
        <tr>
            <th>
                Buscar por
                <select id="cboOPCION_BUSQUEDA">
                    <option value="1">Titulo</option>
                    <option value="2">Autor</option>
                    <option value="3">Descriptor</option>
                    <option value="4">Signatura</option>
                    <option value="5">Todos los campos</option>
                </select>
            </th>
            <td>
                <input type="text" id="txtBUSCA" maxlength="100" formato="buscar" />
            </td>
        </tr>
    </table>
    <table id="tblMaterial" class="tblGrilla">
        <tbody>
        </tbody>
    </table>
    <div id="divPagerMaterial" style="display: none;" class="pagination">
        <a id="aPrimeroMaterial" href="#" onclick="pCargaMaterial(false,0,true,false,false,false);">
            Inicio</a> <a href="#" id="aAnteriorMaterial" onclick="pCargaMaterial(false,0,false,false,true,false);">
                Anterior</a> <span id="spaPaginaActualMaterial"></span>&nbsp;de&nbsp;<span id="spaPaginaFinalMaterial"></span>&nbsp;pagina(s)
        <a id="aSiguienteMaterial" href="#" onclick="pCargaMaterial(false,0,false,true,false,false);">
            Siguiente</a> <a href="#" id="aFinalMaterial" onclick="pCargaMaterial(false,0,false,false,false,true);">
                Final</a><br />
        <span class="count" id="spaCantidadMaterial"></span>
    </div>
    <div id="divAdquisiciones" class="VentanaAdquisicion" style="display: none;">
        <table id="tblAdquisiciones" class="tblGrilla">
            <tbody>
            </tbody>
        </table>
        <div id="divPagerAdquisicion" style="display: none;" class="pagination">
            <a id="aPrimeroAdquisicion" href="#" onclick="pCargaAdquisicion(0,false,0,true,false,false,false);">
                Inicio</a> <a href="#" id="aAnteriorAdquisicion" onclick="pCargaAdquisicion(0,false,0,false,false,true,false);">
                    Anterior</a> <span id="spaPaginaActualAdquisicion"></span>&nbsp;de&nbsp;<span id="spaPaginaFinalAdquisicion"></span>&nbsp;pagina(s)
            <a id="aSiguienteAdquisicion" href="#" onclick="pCargaAdquisicion(0,false,0,false,true,false,false);">
                Siguiente</a> <a href="#" id="aFinalAdquisicion" onclick="pCargaAdquisicion(0,false,0,false,false,false,true);">
                    Final</a><br />
            <span class="count" id="spaCantidadAdquisicion"></span>
        </div>
    </div>
    <div id="divCargando" class="cargando">
        <img alt="Cargado" src="JSCript/JQuery/images/ui-anim_basic_16x16.gif" /><br />
        <strong>Cargando</strong></div>
</div>
<input type="hidden" id="hdnTIPO_CONSULTA" runat="server" value="1" />
<input type="hidden" id="hdnADQUISICION" runat="server" value="0" />
<input type="hidden" id="hdnBANDERA" runat="server" />
<input type="hidden" id="hdnCODIGO" runat="server" value="0X0" />
