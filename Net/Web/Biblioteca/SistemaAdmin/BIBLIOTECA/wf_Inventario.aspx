<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_Inventario.aspx.vb"
    Inherits="Biblioteca.wf_Inventario" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Inventario de Materiales</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />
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

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">
        $(function() {
        $("#<%=chkTIPO_MATERIAL.ClientID%>,#<%=chkFECHA_INGRESO.ClientID%>,#<%=chkRANGO.ClientID%>").bind("click", function() {

                if ($("#<%=chkTIPO_MATERIAL.ClientID%>").is(":checked")) {
                    $("#<%=cboTIPO_MATERIAL.ClientID%>").css("display", "block");
                } else {
                    $("#<%=cboTIPO_MATERIAL.ClientID%>").css("display", "none");
                }

                if ($("#<%=chkFECHA_INGRESO.ClientID%>").is(":checked")) {
                    $("#<%=divFECHA_INGRESO.ClientID%>").css("display", "block");
                } else {
                    $("#<%=divFECHA_INGRESO.ClientID%>").css("display", "none");
                }

                if ($("#<%=chkRANGO.ClientID%>").is(":checked")) {
                    $("#<%=divRANGO_CODIGO.ClientID%>").css("display", "block");
                } else {
                    $("#<%=divRANGO_CODIGO.ClientID%>").css("display", "none");
                }
                
            });
        });

        function pBuscarLibro(obj) {
            $(obj).attr("disabled", "true");
            $("#<%=hdnBANDERA.ClientID%>").val("BUSCA");
            refresh();
        }

        function pMostrarInventario() {
            $($('#btnExportar')).openWin({
                ancho: 200,
                alto: 150,
                centrado: true,
                url: "rptXLS_Inventario.ashx",
                parametros: "",
                nombre: "Inventario"
            });
        }


        function refresh() { $("#wf_Inventario").submit(); }
        		
    </script>

</head>
<body>
    <form id="wf_Inventario" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table summary="Busqueda" class="tblbusca">
            <caption>
                Inventario de Materiales</caption>
            <tbody>
                <tr>
                    <th rowspan="4" width="95px">
                        <b>Buscar por ...</b>
                    </th>
                </tr>
                <tr>
                    <th>
                        <input type="checkbox" id="chkTIPO_MATERIAL" runat="server" />Tipo de Material
                    </th>
                    <td>
                        <select style="display: none;" id="cboTIPO_MATERIAL" runat="server">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        <input type="checkbox" id="chkFECHA_INGRESO" runat="server" />Fecha&nbsp;de&nbsp;ingreso
                    </th>
                    <td>
                        <div style="display: none;" runat="server" id="divFECHA_INGRESO">
                            <label>del</label>
                            <input id="txtFE_INGRESO_INICIAL" formato="fecha" type="text" runat="server" />
                            <label>al</label>
                            <input id="txtFE_INGRESO_FINAL" formato="fecha" type="text" runat="server" />
                        </div>
                    </td>
                </tr>
                <tr>
                    <th style="width: 120px">
                        <input type="checkbox" id="chkRANGO" runat="server" />Rango de Codigo
                    </th>
                    <td>
                        <div style="display: none;" runat="server" id="divRANGO_CODIGO">
                            <label>del</label>
                            <input type="text" maxlength="5" formato="numero" id="txt_rango_ini" runat="server" />
                            <label>al</label>
                            <input type="text" maxlength="5" id="txt_rango_fin" formato="numero" runat="server" />
                        </div>
                    </td>
                </tr>
                <tr>
                    <th>
                        Criterio
                    </th>
                    <td colspan="2">
                        <select runat="server" id="cboOPCION">
                            <option>Titulo</option>
                            <option>Autor</option>
                            <option>Descriptor</option>
                            <option>Ciudad</option>
                            <option>Editorial</option>
                            <option>Signatura</option>
                            <option>Todos los campos</option>
                        </select>
                        <input type="text" id="txtBUSCA" maxlength="100" formato="buscar" onkeypress="pkeyAcepta();"
                            runat="server" />
                    </td>
                </tr>
                <tr>
                    <td colspan="4">
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="3" align="center">
                        <a href="#" id="btnExportar" onclick="pBuscarLibro(this);" class="btnNormal"><span class="excel">Exportar</span></a><label
                            style="float: left">
                            <input type="checkbox" id="chkVER_ADQUISICIONES" runat="server" />Ver Adquisiciones</label>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
