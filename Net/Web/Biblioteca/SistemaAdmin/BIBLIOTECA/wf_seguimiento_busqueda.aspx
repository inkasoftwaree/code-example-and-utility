<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_seguimiento_busqueda.aspx.vb"
    Inherits="Biblioteca.wf_seguimiento_busqueda" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Busqueda de Adquisiciones</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_maskedinput.js" type="text/javascript"></script>

    <link href="JSCript/JQuery/css/ui_datepicker.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/ui_datepicker.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/ui_datepicker-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">
        $(function() {
            $("#chkTIPO_MATERIAL,#chkRANGO,#chkFECHA").bind("click", function() {
                if ($("#chkTIPO_MATERIAL").is(":checked")) {
                    $("#cboTIPO_MATERIAL").css("display", "block");
                } else {
                    $("#cboTIPO_MATERIAL").css("display", "none");
                }
                if ($("#chkRANGO").is(":checked")) {
                    $("#divRANGO_CODIGO").css("display", "block");
                } else {
                    $("#divRANGO_CODIGO").css("display", "none");
                }
                if ($("#chkFECHA").is(":checked")) {
                    $("#divFECHA").css("display", "block");
                } else {
                    $("#divFECHA").css("display", "none");
                }
            });
        });

        function pBuscarSeguimiento(obj) {
            $("#hdnBANDERA").val('BUSCA');
            $(obj).attr("disabled", "true");
            refresh();
        }

        function pAgregarSeguimiento(obj, ID_SEGUIMIENTO, ID_FORMA_ADQUISICION, estadoPag) {
            var txURL = "wf_seguimiento_compra.aspx";
            if (estadoPag == 2) {
                if (ID_FORMA_ADQUISICION == 1) { txURL = "wf_seguimiento_compra.aspx"; }
                if (ID_FORMA_ADQUISICION == 2) { txURL = "wf_seguimiento_compra.aspx"; }
                if (ID_FORMA_ADQUISICION == 3) { txURL = "wf_seguimiento_nueva_adquisicion.aspx"; }
            }
            $(obj).openWin({
                ancho: 700,
                alto: 500,
                centrado: true,
                url: txURL,
                parametros: "ID_SEGUIMIENTO=" + ID_SEGUIMIENTO + "&ID_FORMA_ADQUISICION=" + ID_FORMA_ADQUISICION + "&estadoPag=" + estadoPag,
                nombre: "Compra"
            });
        }

        function Oculta(obj, QT_) {
            if (QT_ == 0) {
                $(obj).css("display", "none");
            }
        }

        function showDetails(p_divName, p_img) {
            if ($("#" + p_divName).css("display") == "block") {
                $("#" + p_divName).css("display", "none");
                $(p_img).attr("src", "images/TreeExpand.gif");
            }
            else {
                $("#" + p_divName).css("display", "block");
                $(p_img).attr("src", "images/TreeCollapse.gif");
            }
        }

        function pEliminarSeguimiento(ID_SEGUMIENTO) {
            var resp = confirm('Se eliminara el SEGUIMIENTO y tambien los libros recibidos que pertenezcan al SEGUIMIENTO, esta seguro(a)?');
            if (resp == true) {
                $("#hdnBANDERA").val('ELIMINASEGUIMIENTO');
                $("#hdnCODIGO").val(ID_SEGUMIENTO);
                refresh();
            }
        }


        function pEliminaAdquisicion(ID_ADQUISICION) {
            if (confirm("Esta seguro(a) de eliminar la Adquisición?")) {
                $("#hdnBANDERA").val('ELIMINAADQUISICION');
                $("#hdnCODIGO").val(ID_ADQUISICION);
                refresh();
            }
        }
        function refresh() { $("#wf_seguimiento_busqueda").submit(); }

    </script>

</head>
<body>
    <form id="wf_seguimiento_busqueda" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table summary="Busqueda" class="tblbusca">
            <caption>
                Buscar pedidos de Adquisiciones</caption>
            <tr>
                <th rowspan="4" width="80px">
                    <b>Buscar por ...</b>
                </th>
                <th width="160px">
                    <input type="checkbox" id="chkTIPO_MATERIAL" runat="server" />Tipo de Material
                </th>
                <td>
                    <!--<option value="02">Articulo</option>-->
                    <select style="display: none;" runat="server" id="cboTIPO_MATERIAL">
                        <option value="01">Monográfico</option>
                        <option value="03">Publicación Periodica</option>
                    </select>
                </td>
            </tr>
            <tr>
                <th style="width: 160px">
                    <input type="checkbox" id="chkRANGO" runat="server" />Codigo Material
                </th>
                <td>
                    <div style="display: none;" runat="server" id="divRANGO_CODIGO">
                        <em>Rango Inicial</em>
                        <input type="text" maxlength="5" formato="numero" id="txt_rango_ini" runat="server" />
                        <em>Rango Final</em>
                        <input type="text" maxlength="5" id="txt_rango_fin" formato="numero" runat="server" />
                    </div>
                </td>
            </tr>
            <tr>
                <th>
                    <input type="checkbox" id="chkFECHA" runat="server" />Fecha de Documento
                </th>
                <td>
                    <div style="display: none;" runat="server" id="divFECHA">
                        <em>del</em>
                        <input id="txtFeIni" formato="fecha" type="text" runat="server" />
                        <em>al</em>
                        <input id="txtFeFin" formato="fecha" type="text" runat="server" />
                    </div>
                </td>
            </tr>
            <tr>
                <th>
                    Material...
                </th>
                <td>
                    <select runat="server" id="cboOPCION">
                        <option value="1">Titulo</option>
                        <option value="6">Signatura</option>
                    </select>
                    <input class="validate[required] text-input" type="text" id="txtBUSCA" maxlength="100"
                        formato="buscar" runat="server" />
                </td>
            </tr>
            <tfoot>
                <tr>
                    <td colspan="3" align="center">
                    <a href="#" onclick="pAgregarSeguimiento(this,0,0,1);" class="btnNormal"> <span class="add">Nuevo&nbsp;Compra,&nbsp;Donación&nbsp;ó&nbsp;Canje</span></a>
                    <a href="#" onclick="pAgregarArticulo(this,0,1);" class="btnNormal"> <span class="add">Nuevo&nbsp;Articulo</span></a>
                        <a href="#" onclick="pBuscarSeguimiento(this);" class="btnNormal"> <span class="search">Buscar</span></a>
                       
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <caption>
                Listado de pedidos de Adquisiciones</caption>
            <asp:Repeater EnableViewState="False" ID="rptSEGUIMIENTO" runat="server">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Forma Ingreso
                            </th>
                            <th>
                                Documento
                            </th>
                            <th>
                                Factura
                            </th>
                            <th>
                                Monto
                            </th>
                            <th>
                                &nbsp;
                            </th>
                            <th>
                                &nbsp;
                            </th>
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tbody>
                        <tr>
                            <td class="id" >
                                    <%#Eval("ID_SEGUIMIENTO")%>&nbsp;<img alt="Detalle" style="cursor: hand;"
                                        id='img_<%# Eval("ID_SEGUIMIENTO")%>' onload="Oculta(this,<%# Eval("qt_seguimiento_detalle")%>);"
                                        onclick="showDetails('div_<%# Eval("ID_SEGUIMIENTO")%>',this);" src="Images\TreeExpand.gif"
                                        border="0" />
                            </td>
                            <td>
                                <%# If(Eval("ID_FORMA_ADQUISICION")=1,"Compra","Canje o Donación") %>
                            </td>
                            <td>
                                <%#Eval("TX_TIPO_DOCUMENTO")%>
                                <%#Eval("TX_DOCUMENTO")%>
                                del
                                <%#UTILITARIO.Funciones.Fecha(Eval("FE_DOCUMENTO"))%>
                            </td>
                            <td>
                                <%#Eval("tx_factura")%>
                                <%#UTILITARIO.Funciones.Fecha(Eval("FE_FACTURA"))%>
                            </td>
                            <td style="text-align: right;">
                                <%#Eval("nu_monto")%>
                            </td>
                            <td>
                                <a href="#" onclick="pAgregarSeguimiento(this,<%#Eval("ID_SEGUIMIENTO")%>,<%#Eval("ID_FORMA_ADQUISICION")%>,2);"
                                    class="btnGrilla"><span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminarSeguimiento(<%#Eval("ID_SEGUIMIENTO")%>);" class="btnGrilla"><span class="delete">Eliminar</span></a>
                            </td>
                        </tr>
                        <tr id="div_<%# Eval("ID_SEGUIMIENTO")%>" style="display: none">
                            <td>
                                &nbsp;
                            </td>
                            <td colspan="6">
                                <table class="tblGrilla">
                                    <asp:Repeater OnItemDataBound="rptSEGUIMIENTO_DETALLE_ItemDataBound" ID="rptSEGUIMIENTO_DETALLE"
                                        DataSource='<%# lst_detalle_seguimiento(Eval("ID_SEGUIMIENTO")) %>' runat="server">
                                        <HeaderTemplate>
                                            <thead>
                                                <tr>
                                                    <th>
                                                        ID
                                                    </th>
                                                    <th>
                                                        Tipo Material
                                                    </th>
                                                    <th>
                                                        Titulo
                                                    </th>
                                                    <th>
                                                        Autor
                                                    </th>
                                                    <th>
                                                        Cant/Peri
                                                    </th>
                                                    <th>
                                                    </th>
                                                </tr>
                                            </thead>
                                        </HeaderTemplate>
                                        <ItemTemplate>
                                            <tbody>
                                                <tr>
                                                    <td class="id" ><%# Eval("ID_MATERIAL")%></td>
                                                    <td>
                                                        <%# If(Eval("ID_TIPO_MATERIAL")=1,"Monografico","Publicación Periodica")%>
                                                    </td>
                                                    <td>
                                                        <%# Eval("TX_TITULO_MATERIAL")%>
                                                    </td>
                                                    <td>
                                                        <%# Eval("TX_AUTOR_MATERIAL")%><%# Eval("PUB_PERIODICA_TX_EDITOR")%>
                                                    </td>
                                                    <td style="text-align: center;">
                                                        <span runat="server" id="spaPERIODICIDAD">
                                                            <%# Eval("TX_PERIODICIDAD")%></span> <span runat="server" id="spaCANTIDAD">
                                                                <%# Eval("NU_CANTIDAD_ORDENADA")%></span>
                                                    </td>
                                                    <td>
                                                        <span runat="server" id="spaRECIBIR"><a href="#" onclick="pAgregarAdquisicion(this,<%# Eval("ID_MATERIAL")%>,<%# Eval("ID_TIPO_MATERIAL")%>,0,<%# Eval("ID_SEGUIMIENTO")%>,<%# Eval("ID_SEGUIMIENTO_DETALLE")%>,1);"
                                                            class="btnGrilla">
                                                            <img src="images/ok32.png" alt="" />Recibir</a></span>
                                                    </td>
                                                </tr>
                                            </tbody>
                                        </ItemTemplate>
                                    </asp:Repeater>
                                </table>
                            </td>
                        </tr>
                    </tbody>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        <uc2:Pager ID="Pager1" runat="server" />
    </div>
    <input id="hdnBANDERA" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    </form>
</body>
</html>
