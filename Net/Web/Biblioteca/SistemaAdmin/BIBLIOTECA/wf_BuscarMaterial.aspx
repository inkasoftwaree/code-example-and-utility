<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_BuscarMaterial.aspx.vb"
    Inherits="Biblioteca.wf_BuscarMaterial" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<%@ Register Src="Controles/ucCriterioMaterial.ascx" TagName="ucCriterioMaterial"
    TagPrefix="uc3" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Buscar Materiales</title>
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

        function pEliminarMaterial(ID_TIPO_MATERIAL, ID_MATERIAL, ID_ANALITICO) {
            if (confirm('Seguro desea eliminar el registro?')) {
                $("#hdnBANDERA").val('ELIMINA');
                $("#hdnCODIGO").val(ID_TIPO_MATERIAL + 'X' + ID_MATERIAL + 'X' + ID_ANALITICO);
                refresh();
            }
        }

        function pkeyAcepta() {
            if (event.keyCode == 13 && $('#btnBusca').attr("disabled") == false) {
                pBuscarMaterial();
            }
        }

        function pBuscarMaterial() {
            $('#btnBusca').attr("disabled", true);
            $("#hdnBANDERA").val('BUSCA');
            refresh();
        }


        //Cambia estado del Material
        function pMuestaCBOEstado(lnkESTADO_, ID_TIPO_MATERIAL, ID_MATERIAL, ID_ANALITICO, ID_EST_REG) {
            var cboESTADO_ = $(lnkESTADO_).parent().get(0).children[1];
            $(lnkESTADO_).css('display', 'none');
            $(cboESTADO_).css('display', 'block');
            $(cboESTADO_).val(ID_EST_REG);
        }

        function pCambiaEstado(ID_TIPO_MATERIAL, ID_MATERIAL, ID_ANALITICO, cboESTADO_) {
            if ($(cboESTADO_).val() != "-1") {
                $("#hdnCODIGO").val(ID_TIPO_MATERIAL + 'X' + ID_MATERIAL + 'X' + ID_ANALITICO + 'X' + $(cboESTADO_).val());
                $("#hdnBANDERA").val('CAMBIAESTADO');
                refresh();
            }
            else {
                var lnkESTADO_ = $(cboESTADO_).parent().get(0).children[0];
                $(lnkESTADO_).css('display', 'block');
                $(cboESTADO_).css('display', 'none');
            }
        }
        //Fin Cambia estado del Material
        function refresh() { $("#wf_BuscarMaterial").submit(); }
    </script>

</head>
<body>
    <form id="wf_BuscarMaterial" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <uc3:ucCriterioMaterial ID="ucCriterioMaterial1" runat="server" />
        <table class="tblGrilla">
            <asp:Repeater runat="server" EnableViewState="false" ID="rptMATERIAL">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Referencia
                            </th>
                            <th>
                                Material
                            </th>
                            <th>
                            </th>
                            <th>
                                Estado
                            </th>
                            <th>
                            </th>
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tbody>
                        <tr>
                            <td class="id">
                                <%# Eval("ID_MATERIAL")%>:<%#Eval("ID_ANALITICO")%><br />
                            </td>
                            <td>
                                <font color="#336699">Tipo:</font><%#Eval("TX_TIPO_MATERIAL")%><br>
                                <font color="#336699">Fec. Ing.:</font><%#Eval("FE_CRE")%><br>
                                <font color="#336699">Signatura:</font><%#Eval("TX_SIGNATURA_MATERIAL")%>
                            </td>
                            <td>
                                <font color="#336699">Autor:</font>&nbsp;<%#Eval("TX_AUTOR_MATERIAL")%><br>
                                <font color="#336699">Titulo:</font>&nbsp;<%#Eval("TX_TITULO_MATERIAL")%>
                                <%#Eval("TX_TITULO_ANALITICO")%>
                                <%#Eval("TX_AUTOR_ANALITICO")%>
                            </td>
                            <td>
                                <a href="#" onclick="pVisualizarMaterial(this,<%#Eval("ID_TIPO_MATERIAL")%>,<%#Eval("ID_MATERIAL")%>,<%#Eval("ID_ANALITICO")%>,<%#Eval("ID_ADQUISICION")%>,2);"
                                    class="btnGrilla"><span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a id="lnk_estado" class="btnGrilla" onclick="pMuestaCBOEstado(this,<%# Eval("ID_TIPO_MATERIAL") %>,<%# Eval("ID_MATERIAL") %>,<%#Eval("ID_ANALITICO")%>,<%# Eval("ID_EST_REG") %>);">
                                    <span class="e<%# Eval("ID_EST_REG") %>">
                                        <%#If(Eval("ID_EST_REG") = 1, "ACTIVO", "INACTIVO")%></span></a>
                                <select style="display: none;" onchange="pCambiaEstado(<%# Eval("ID_TIPO_MATERIAL") %>,<%#Eval("ID_MATERIAL")%>,<%#Eval("ID_ANALITICO")%>,this)"
                                    id="cboESTADO">
                                    <option value="1">Activo</option>
                                    <option value="0">Inactivo</option>
                                    <option value="-1">&laquo;&laquo; Cancelar</option>
                                </select>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminarMaterial(<%# Eval("ID_TIPO_MATERIAL")%>,<%# Eval("ID_MATERIAL")%>,<%#Eval("ID_ANALITICO")%>);"
                                    class="btnGrilla"><span class="delete">Eliminar</span></a>
                            </td>
                        </tr>
                    </tbody>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        <uc2:Pager ID="Pager1" runat="server" />
    </div>
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
