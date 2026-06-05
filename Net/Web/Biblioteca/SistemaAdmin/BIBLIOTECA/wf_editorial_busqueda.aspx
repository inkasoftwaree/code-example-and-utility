<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_editorial_busqueda.aspx.vb"
    Inherits="Biblioteca.wf_editorial_busqueda" %>

<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Gestionar Editorial</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">
     
        function pEliminaEditorial(ID_EDITORIAL) {
            if (confirm('¿Esta seguro desea eliminar el Editorial?')) {
                document.getElementById('hdnBANDERA').value = 'ELIMINA';
                document.getElementById('hdnCODIGO').value = ID_EDITORIAL;
                refresh();
            }
        }

        function pBuscarEditorial() {           
                $('#btnBuscar').attr("disabled") == true;
                $("#hdnBANDERA").val('BUSCA');
                refresh();
        }

        function pExportarEditorial(obj) {
            $(obj).openWin({
                ancho: 100,
                alto: 150,
                centrado: true,
                url: "wf_editorial_xls.aspx",
                parametros: "TX_EDITORIAL=" + $("#txtTX_EDITORIAL").val(),
                nombre: "Editorial"
            });
        }

        function refresh() { $("#wf_editorial_busqueda").submit(); }	
    </script>

</head>
<body>
    <form defaultfocus="txtTX_EDITORIAL" id="wf_editorial_busqueda" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table summary="busqueda" class="tblbusca">
            <caption>
                Gestionar Editorial</caption>
            <tbody>
                <tr>
                    <th style="width: 180px">
                        Nombre Editorial
                    </th>
                    <td>
                        <input type="text" id="txtTX_EDITORIAL" formato="buscar" maxlength="100" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2" align="center">
                        <a href="#" onclick="pAgregarEditorial(this,0,1);" class="btnNormal"><span class="add">
                            Nuevo</span></a><a href="#" onclick="pBuscarEditorial();" class="btnNormal"> <span
                                class="search">Buscar</span></a><a href="#" onclick="pExportarEditorial(this);" class="btnNormal">
                                    <span class="excel">Exportar</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" EnableViewState="false" ID="rptEDITORIAL">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                            </th>
                            <th>
                                Nombre Editorial
                            </th>
                            <th>
                                Ciudad
                            </th>
                            <th>
                            </th>
                            <th>
                            </th>
                            <th>
                            </th>
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tbody>
                        <tr>
                            <td class="id" >
                               
                                    <%#Eval("ID_EDITORIAL")%>
                            </td>
                            <td>
                                <%#Eval("TX_EDITORIAL")%>
                            </td>
                            <td>
                                <%#Eval("TX_CIUDAD")%>
                            </td>
                            <td>
                                <a href="#" onclick="pAgregarEditorial(this,<%#Eval("ID_EDITORIAL")%>,2);" class="btnGrilla">
                                    <span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminaEditorial(<%#Eval("ID_EDITORIAL")%>);" class="btnGrilla">
                                    <span class="delete">Eliminar</span></a>
                            </td>
                            <td>
                                <a class="btnGrilla" onclick="pMuestaCBOEstado(this,<%# Eval("ID_EST_REG") %>);"><span
                                    class="e<%# Eval("ID_EST_REG") %>">
                                    <%#If(Eval("ID_EST_REG") = 1, "ACTIVO", "INACTIVO")%></span></a>
                                <select style="display: none;" onchange="pCambiaEstado(<%#Eval("ID_EDITORIAL")%>,this,1)"
                                    id="cboESTADO">
                                    <option value="1">Activo</option>
                                    <option value="0">Inactivo</option>
                                    <option value="-1">&laquo;&laquo; Cancelar</option>
                                </select>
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
