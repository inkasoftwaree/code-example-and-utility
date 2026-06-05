<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_seguimiento_compra.aspx.vb"
    Inherits="Biblioteca.wf_seguimiento_compra" %>

<%@ Register Src="Controles/ucEtiquetaMaterial.ascx" TagName="ucEtiquetaMaterial"
    TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Compra</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/cssTab.css" type="text/css" rel="stylesheet" media="all" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery-ui.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui_core.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_widget.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_position.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_autocomplete.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_maskedinput.js" type="text/javascript"></script>

    <link href="JSCript/JQuery/css/ui_datepicker.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/ui_datepicker.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/ui_datepicker-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        $(function() {
            $("#wf_seguimiento_compra").validationEngine({ promptPosition: "topLeft", scroll: false });
            pAutocomplete($("#txtTX_EDITORIAL"), $("#ulEDITORIAL"), "ConsultasJSON.aspx", "EDITORIAL", 1);
            pAutocomplete($("#txtTX_DISTRIBUIDOR"), $("#ulDISTRIBUIDOR"), "ConsultasJSON.aspx", "DISTRIBUIDOR", 1);


        });


        function pGrabarSeguimiento(obj) {
            if ($("#wf_seguimiento_compra").validationEngine('validate') == true) {
                $("#hdnDISTRIBUIDOR").val(pGetItems($("#ulDISTRIBUIDOR")));
                $("#hdnEDITORIAL").val(pGetItems($("#ulEDITORIAL")));
                $('#btnGraba').attr("disabled", true);
                $("#hdnBANDERA").val('GRABA');
                refresh();
            }
        }

        function pEliminaSeguimientoDetalle(ID_SEGUIMIENTO, ID_SEGUIMIENTO_DETALLE) {
            var resp = confirm('Se eliminara el registro y tambien los libros recibidos, esta seguro(a)?');
            if (resp == true) {
                $("#hdnBANDERA").val('ELIMINASEGUIMIENTODETALLE');
                $("#hdnCODIGO").val(ID_SEGUIMIENTO + 'X' + ID_SEGUIMIENTO_DETALLE);
                refresh();
            }
        }

        function refresh() { $("#wf_seguimiento_compra").submit(); }
    </script>

</head>
<body>
    <form id="wf_seguimiento_compra" defaultfocus="txtTX_MEMO_PEDIDO" method="post" runat="server">
    <ul id="tabmenu">
        <li><a runat="server" id="liCOMPRA" class="active" href="wf_seguimiento_compra.aspx?estadoPag=1&ID_SEGUIMIENTO=0&ID_FORMA_ADQUISICION=1">
            Compra</a></li>
        <li><a runat="server" id="liDONACION" href="wf_seguimiento_compra.aspx?estadoPag=1&ID_SEGUIMIENTO=0&ID_FORMA_ADQUISICION=2">
            Donación o Canje</a></li>
    </ul>
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <tbody>
                <tr>
                    <th style="width: 35%;">
                        <em>Número/Fecha</em>
                        <select runat="server" id="cboTIPO_DOCUMENTO">
                        </select>
                    </th>
                    <td>
                        <input class="validate[required] text-input" id="txtTX_DOCUMENTO" type="text" style="width: 130px;"
                            maxlength="100" runat="server" /><input id="txtFE_DOCUMENTO" class="validate[required] text-input"
                                formato="fecha" type="text" runat="server" />
                    </td>
                </tr>
                <tr runat="server" id="trCOMPRA1">
                    <td>
                        <asp:CheckBox runat="server" AutoPostBack="true" ID="chkCAJA_CHICA" Text="Caja Chica" />
                    </td>
                </tr>
                <tr runat="server" id="trORDEN_COMPRA">
                    <th>
                        Número/Fecha Orden Compra
                    </th>
                    <td>
                        <input id="txtNU_ORDEN_COMPRA" formato="numero" type="text" maxlength="9" runat="server" /><input
                            id="txtFE_ORDEN_COMPRA" formato="fecha" type="text" maxlength="10" runat="server" />
                    </td>
                </tr>
                <tr runat="server" id="trCOMPRA2">
                    <th>
                        Monto
                    </th>
                    <td>
                        <input id="txtNU_MONTO" formato="moneda" type="text" maxlength="9" runat="server" />
                    </td>
                </tr>
                <tr runat="server" id="trCOMPRA3">
                    <th>
                        Número/Fecha Factura
                    </th>
                    <td>
                        <input id="txtTX_FACTURA" style="width: 130px;" type="text" maxlength="100" runat="server" /><input
                            id="txtFE_FACTURA" formato="fecha" type="text" runat="server" />
                    </td>
                </tr>
                <tr runat="server" id="trCOMPRA4">
                    <th>
                        <a href="#" onclick="pAgregarEditorial(this,0,1);" class="btnNormal"><span class="add">
                            &nbsp;</span></a>Editorial
                    </th>
                    <td>
                        <ul runat="server" id="ulEDITORIAL" class="tagit">
                        </ul>
                        <input runat="server" id="txtTX_EDITORIAL" formato="autocompleta" maxlength="100" />
                        <input id="hdnEDITORIAL" type="hidden" runat="server" />
                    </td>
                </tr>
                <tr runat="server" id="trCOMPRA5">
                    <th>
                        <a href="#" onclick="pAgregarDistribuidor(this,0,1);" class="btnNormal"><span class="add">
                            &nbsp;</span></a>Distribuidor
                    </th>
                    <td>
                        <ul runat="server" id="ulDISTRIBUIDOR" class="tagit">
                        </ul>
                        <input runat="server" id="txtTX_DISTRIBUIDOR" formato="autocompleta" maxlength="100" />
                        <input id="hdnDISTRIBUIDOR" type="hidden" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Observación
                    </th>
                    <td>
                        <textarea cols="0" rows="0" maxlength="250" runat="server" id="txtTX_OBSERVACION"></textarea>
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2">
                        <a href="#" onclick="pGrabarSeguimiento(this);" class="btnNormal"><span class="save">
                            Grabar</span></a> <a href="#" id="btnAgregarMaterial" runat="server" onclick="pAgregarMaterialSeguimiento(this,$('#hdnID_SEGUIMIENTO').val(),0,0,1,1,1);"
                                class="btnNormal"><span class="add">Agregar&nbsp;Material&nbsp;o&nbsp;Publicación</span></a>
                        <a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <caption>
                Materiales a Comprar</caption>
            <asp:Repeater runat="server" ID="rptSEGUIMIENTO_DETALLE">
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
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tbody>
                        <tr>
                            <td class="id">
                             
                                    <%# Eval("ID_MATERIAL")%>
                            </td>
                            <td>
                                <%# If(Eval("ID_TIPO_MATERIAL")=1,"Monografico","Publicación Periodica")%>
                            </td>
                            <td>
                                <%# Eval("TX_TITULO_MATERIAL")%><span runat="server" id="spaEDITAR"><a href="#" onclick="pAgregarMaterialSeguimiento(this,$('#hdnID_SEGUIMIENTO').val(),<%#Eval("ID_SEGUIMIENTO_DETALLE")%>,<%#Eval("ID_MATERIAL")%>,<%#Eval("ID_TIPO_MATERIAL")%>,<%#Eval("FL_PREINGRESO")%>,2);"
                                    class="btnGrilla"><span class="edit">Editar</span></a></span>
                            </td>
                            <td>
                                <%# Eval("TX_AUTOR_MATERIAL")%><%# Eval("PUB_PERIODICA_TX_EDITOR")%>
                            </td>
                            <td style="text-align: center;">
                                <table>
                                    <asp:Repeater runat="server" OnItemDataBound="rptRECIBIR_MONOGRAFICO_ItemDataBound"
                                        ID="rptRECIBIR_MONOGRAFICO" DataSource='<%# fCargarAdquisiciones(Eval("ID_SEGUIMIENTO"),Eval("ID_SEGUIMIENTO_DETALLE"),Eval("ID_TIPO_MATERIAL"),Eval("ID_MATERIAL"),Eval("NU_CANTIDAD_ORDENADA")) %>'>
                                        <ItemTemplate>
                                            <tbody>
                                                <tr>
                                                    <td>
                                                        <%# Container.ItemIndex +1 %>.-
                                                    </td>
                                                    <td>
                                                        <span runat="server" id="spaRECIBIDO"><a href="#" onclick="pAgregarAdquisicion(this,<%# Eval("ID_MATERIAL")%>,<%# Eval("ID_TIPO_MATERIAL")%>,0,<%# Eval("ID_SEGUIMIENTO")%>,<%# Eval("ID_SEGUIMIENTO_DETALLE")%>,1);"
                                                            class="btnGrilla">
                                                            <img src="images/ok32.png" alt="" />Recibir</a> </span>
                                                    </td>
                                                </tr>
                                            </tbody>
                                        </ItemTemplate>
                                    </asp:Repeater>
                                </table>
                                <span runat="server" id="spaPERIODICIDAD">
                                    <%# Eval("TX_PERIODICIDAD")%></span>
                            </td>
                        </tr>
                    </tbody>
                </ItemTemplate>
            </asp:Repeater>
        </table>
    </div>
    <input id="hdnBANDERA" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnID_SEGUIMIENTO" type="hidden" runat="server" />
    <input id="hdnID_FORMA_ADQUISICION" type="hidden" runat="server" />
    </form>
</body>
</html>
