<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_prestamo_busqueda.aspx.vb"
    Inherits="Biblioteca.wf_prestamo_busqueda" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<%@ Register Src="Controles/ucEtiquetaMaterial.ascx" TagName="ucEtiquetaMaterial"
    TagPrefix="uc2" %>
<%@ Register Src="Controles/ucBuscarMaterial.ascx" TagName="ucBuscarMaterial" TagPrefix="uc3" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Gestionar Prestamos</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery-ui.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui_core.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_widget.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_position.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_autocomplete.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_maskedinput.js" type="text/javascript"></script>

    <link href="JSCript/JQuery/css/ui_datepicker.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/ui_datepicker.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/ui_datepicker-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        $(function() {
            pAutocomplete($("#txtTX_CLIENTE"), $("#ulCLIENTE"), "ConsultasJSON.aspx", "CLIENTE", 1);
            $("#chkFECHA").bind("click", function() {
                if ($("#chkFECHA").is(":checked")) {
                    $("#divFechaPrestamo").css("display", "block");
                } else {
                    $("#divFechaPrestamo").css("display", "none");
                }
            });
        });

        function pBuscarPrestamo(obj) {
            $("#hdnCLIENTE").val(pGetItems($("#ulCLIENTE"), true));
            $("#hdnBANDERA").val('BUSCA');
            refresh();
        }

        function pEliminarLibroPrestado(obj, ID_PRESTAMO, ID_MATERIAL, ID_ADQUISICION) {
            if (confirm('¿Esta seguro desea eliminar el Libro Seleccionado?')) {
                $("#hdnCODIGO").val(ID_PRESTAMO + 'X' + ID_MATERIAL + 'X' + ID_ADQUISICION);
                $("#hdnBANDERA").val('ELIMINARLIBROPRESTADO');
                refresh();
            }
        }

        function pAnularLibroPrestado(obj, ID_PRESTAMO, ID_MATERIAL, ID_ADQUISICION) {
            if (confirm('¿Esta seguro desea Anular el Libro Seleccionado?')) {
                $("#hdnCODIGO").val(ID_PRESTAMO + 'X' + ID_MATERIAL + 'X' + ID_ADQUISICION);
                $("#hdnBANDERA").val('ANULARLIBROPRESTADO');
                refresh();
            }
        }

        function pDevolverPrestamo(obj, ID_PRESTAMO, ID_MATERIAL, ID_ADQUISICION) {
            $(obj).openWin({
                ancho: 520,
                alto: 430,
                centrado: true,
                url: "wf_prestamo_devolucion.aspx",
                parametros: "ID_PRESTAMO=" + ID_PRESTAMO + "&ID_MATERIAL=" + ID_MATERIAL + "&ID_ADQUISICION=" + ID_ADQUISICION,
                nombre: "Devolver"
            });
        }

        function pAgregarPrestamo(obj, ID_PRESTAMO, estadoPag) {
            $(obj).openWin({
                ancho: 700,
                alto: 550,
                centrado: true,
                url: "wf_prestamo.aspx",
                parametros: "ID_PRESTAMO=" + ID_PRESTAMO + "&estadoPag=" + estadoPag,
                nombre: "Prestamo"
            });
        }

        function pExportarPrestamo(obj) {
            var ID_CLIENTE = pGetItems($("#ulCLIENTE"));
            var ID_MATERIAL = 0;
            var FE_INICIAL = "";
            var FE_FINAL = "";
            if ($("#chkFECHA").is(":checked")) {
                FE_INICIAL = $("#txtFE_INICIO").val();
                FE_FINAL = $("#txtFE_FIN").val();
            }

            $(obj).openWin({
                ancho: 100,
                alto: 150,
                centrado: true,
                url: "repXLS_Prestamo.ashx",
                parametros: "ID_CLIENTE=" + ID_CLIENTE + "&ID_MATERIAL=" + ID_MATERIAL + "&FE_INICIAL=" + FechaBD(FE_INICIAL) + "&FE_FINAL=" + FechaBD(FE_FINAL),
                nombre: "Prestamos"
            });
        }


        function pBorrarMaterial() {           
            $("#hdnBANDERA").val('BORRARMATERIAL');
            refresh();
        }


        function refresh() {
            $("#wf_prestamo_busqueda").submit();
        }

    </script>

</head>
<body>
    <form id="wf_prestamo_busqueda" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" runat="server" EnableViewState="False"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table class="tblbusca">
            <caption runat="server" id="capTITULO">
                Gestionar Prestamos</caption>
            <tr>
                <th>
                    Tipo Prestamo
                </th>
                <td>
                    <select id="cboTIPO_PRESTAMO" runat="server">
                        <option value="1">Todos los Prestamos</option>
                        <option value="3">Prestamos Vencidos</option>
                    </select>
                </td>
            </tr>
            <tr>
                <th>
                    <input type="checkbox" id="chkFECHA" runat="server" />Fecha de Prestamo
                </th>
                <td>
                    <div style="display: none;" id="divFechaPrestamo" runat="server">
                        <label>
                            del</label>
                        <input id="txtFE_PRESTAMO_INICIO" formato="fecha" type="text" runat="server" />
                        <label>
                            al</label>
                        <input id="txtFE_PRESTAMO_FINAL" formato="fecha" type="text" runat="server" />
                    </div>
                </td>
            </tr>
            <tr>
                <th>
                    Cliente
                </th>
                <td>
                    <ul runat="server" id="ulCLIENTE" class="tagit">
                    </ul>
                    <input id="hdnCLIENTE" type="hidden" runat="server" />
                    <input runat="server" id="txtTX_CLIENTE" formato="autocompleta" maxlength="100" />
                </td>
            </tr>
            <tr>
                <th>
                    Material
                    <uc3:ucBuscarMaterial ID="ucBuscarMaterial1" runat="server" />
                    <a href="#" onclick="pBorrarMaterial();" class="btnNormal"><span class="delete">&nbsp;</span></a>
                </th>
                <td>
                    
                    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
                    <uc2:ucEtiquetaMaterial ID="ucEtiquetaMaterial2" runat="server" />
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <a href="#" onclick="pAgregarPrestamo(this,0,1);" class="btnNormal"><span class="add">
                        Nuevo</span></a><a href="#" onclick="pBuscarPrestamo(this);" class="btnNormal"> <span
                            class="search">Buscar</span></a> <a href="#" onclick="pExportarPrestamo(this);" class="btnNormal">
                                <span class="excel">Exportar</span></a>
                </td>
            </tr>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" ID="rptPRESTAMO">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                Fecha
                            </th>
                            <th>
                                Cliente
                            </th>
                            <th>
                            </th>
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tr>
                        <td>
                            <b>
                                <%# UTILITARIO.Funciones.Fecha(Eval("FE_PRESTAMO"))%></b>
                        </td>
                        <td>
                            <b>
                                <%# String.Concat(Eval("TX_NOMBRE")," ",Eval("TX_APELLIDO_P"), " ", Eval("TX_APELLIDO_M")) %></b>
                        </td>
                        <td>
                            <span runat="server" id="spaEDITA"><a href="#" onclick="pAgregarPrestamo(this,<%#Eval("ID_PRESTAMO")%>,2);"
                                class="btnGrilla"><span class="edit">Editar</span></a> </span>
                        </td>
                    </tr>
                    <tr>
                        <td>
                        </td>
                        <td colspan="2">
                            <table class="tblSubGrilla">
                                <asp:Repeater runat="server" OnItemDataBound="rptMATERIAL_ItemDataBound" DataSource='<%# fPrestamoDetalle(Eval("ID_PRESTAMO")) %>'
                                    ID="rptMATERIAL">
                                    <ItemTemplate>
                                        <tbody>
                                            <tr>
                                                <th class="numero">
                                                    <b>
                                                        <%# Container.ItemIndex + 1 %></b>
                                                </th>
                                                <th>
                                                    <b>Devolucion</b>
                                                </th>
                                                <td>
                                                    <b>
                                                        <%# UTILITARIO.Funciones.Fecha(Eval("FE_DEVOLUCION")) %></b>
                                                </td>
                                                <th>
                                                    <b>Devolucion Efectiva</b>
                                                </th>
                                                <td>
                                                    <b>
                                                        <%# UTILITARIO.Funciones.Fecha(Eval("FE_DEVOLUCION_EFECTIVA")) %></b> <span runat="server"
                                                            id="spaDEVOLVER"><a href="#" onclick="pDevolverPrestamo(this,<%#Eval("ID_PRESTAMO")%>,<%#Eval("ID_MATERIAL")%>,<%#Eval("ID_ADQUISICION")%>);"
                                                                class="btnGrilla"><span class="acepta">Devolver</span></a></span>
                                                </td>
                                                <td>
                                                    <span runat="server" id="spaOPCIONES"><a style="display: none; visibility: hidden;"
                                                        href="#" onclick="pAnularLibroPrestado(this,<%#Eval("ID_PRESTAMO")%>,<%#Eval("ID_MATERIAL")%>,<%#Eval("ID_ADQUISICION")%>);"
                                                        class="btnGrilla"><span class="cancela">Anular</span></a><a href="#" onclick="pEliminarLibroPrestado(this,<%#Eval("ID_PRESTAMO")%>,<%#Eval("ID_MATERIAL")%>,<%#Eval("ID_ADQUISICION")%>);"
                                                            class="btnGrilla"><span class="delete">Eliminar</span></a></span>
                                                </td>
                                            </tr>
                                            <tr>
                                                <td colspan="6">
                                                    <input type="hidden" id="hdnID_ADQUISICION" runat="server" value='<%# Eval("ID_ADQUISICION")%>' />
                                                    <uc2:ucEtiquetaMaterial ID_MATERIAL_X_ADQUISICION='<%# Eval("ID_ADQUISICION")%>'
                                                        ID="ucEtiquetaMaterial1" runat="server" />
                                                </td>
                                            </tr>
                                        </tbody>
                                    </ItemTemplate>
                                    <SeparatorTemplate>
                                        <tr>
                                            <td colspan="6">
                                                <br />
                                            </td>
                                        </tr>
                                    </SeparatorTemplate>
                                </asp:Repeater>
                            </table>
                        </td>
                    </tr>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        <uc2:Pager ID="Pager1" runat="server" />
    </div>
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    <input id="hdnCRITERIO" runat="server" type="hidden" />
    </form>
</body>
</html>
