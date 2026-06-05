<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_autor_busqueda.aspx.vb"
    Inherits="Biblioteca.wf_autor_busqueda" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Gestionar Autores</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        function pEliminaAutor(ID_AUTOR) {
            if (confirm('¿Esta seguro desea eliminar el Autor?')) {
                document.getElementById('hdnBANDERA').value = 'ELIMINA';
                document.getElementById('hdnCODIGO').value = ID_AUTOR;
                refresh();
            }
        }

        function pBuscarAutor() {
            $('#btnBuscar').attr("disabled") == true;
            $("#hdnBANDERA").val('BUSCA');
            refresh();
        }

        function pExportarAutor(obj) {
            $(obj).openWin({
                ancho: 200,
                alto: 150,
                centrado: true,
                url: "repXLS_Autor.ashx",
                parametros: "TX_AUTOR=" + $("#txtTX_AUTOR").val(),
                nombre: "Autor"
            });
        }

        function p_Bucar_Material(id_autor) {
            window.top.location.href = 'frm_Buscar_Material.aspx?fl_opcion=AUTOR&id_autor=' + id_autor;
        }

        function refresh() { $("#wf_autor_busqueda").submit(); }	
    </script>

</head>
<body>
    <form id="wf_autor_busqueda" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table summary="Busqueda" class="tblbusca">
            <caption>
                Gestionar Autores</caption>
            <tbody>
                <tr>
                    <th width="150px">
                        Tipo Autor
                    </th>
                    <td>
                        <select runat="server" id="cbo_tipo">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        Nombre Autor
                    </th>
                    <td>
                        <input type="text" id="txtTX_AUTOR" formato="buscar" maxlength="100" class="validate[required] text-input"
                            runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2" align="center">
                        <a href="#" onclick="pAgregarAutor(this,0,1);" class="btnNormal"><span class="add">Nuevo</span></a>&nbsp;<a
                            href="#" onclick="pBuscarAutor();" class="btnNormal"> <span class="search">Buscar</span></a>&nbsp;<a
                                href="#" onclick="pExportarAutor(this);" class="btnNormal"> <span class="excel">
                                    Exportar</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" ID="rptAUTOR">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Tipo Autor
                            </th>
                            <th>
                                Nombre del Autor
                            </th>
                            <th>
                                Libros Vinculados
                            </th>
                            <th>
                            </th>
                            <th>
                            </th>
                            <th>
                                Estado
                            </th>
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tbody>
                        <tr>
                            <td class="id" >
                                    <%#Eval("ID_AUTOR")%>
                            </td>
                            <td>
                                <%#Eval("TX_TIPO_AUTOR")%>
                            </td>
                            <td>
                                <%#Eval("TX_AUTOR")%>
                            </td>
                            <td>
                               <%#Eval("QT_MATERIALES")%>
                            </td>
                            <td>
                                <a href="#" onclick="pAgregarAutor(this,<%#Eval("ID_AUTOR")%>,2);" class="btnGrilla">
                                    <span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminaAutor(<%#Eval("ID_AUTOR")%>);" class="btnGrilla"><span
                                    class="delete">Eliminar</span></a>
                            </td>
                            <td>
                                <a class="btnGrilla" onclick="pMuestaCBOEstado(this,<%# Eval("ID_EST_REG") %>);"><span
                                    class="e<%# Eval("ID_EST_REG") %>">
                                    <%#If(Eval("ID_EST_REG") = 1, "ACTIVO", "INACTIVO")%></span></a>
                                <select style="display: none;" onchange="pCambiaEstado(<%#Eval("ID_AUTOR")%>,this,1)"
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
