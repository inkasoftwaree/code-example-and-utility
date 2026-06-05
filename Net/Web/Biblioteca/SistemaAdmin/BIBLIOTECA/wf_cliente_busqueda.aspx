<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_cliente_busqueda.aspx.vb"
    Inherits="Biblioteca.wf_cliente_busqueda" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Gestionar Clientes</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">
        function pEliminaCliente(ID_CLIENTE) {
            if (confirm('¿Esta seguro desea eliminar el Cliente?')) {
                document.getElementById('hdnBANDERA').value = 'ELIMINA';
                document.getElementById('hdnCODIGO').value = ID_CLIENTE;
                refresh();
            }
        }

        function pBuscarCliente() {
            $('#btnBuscar').attr("disabled") == true;
            $("#hdnBANDERA").val('BUSCA');
            refresh();
        }



        function refresh() { $("#wf_cliente_busqueda").submit(); }	
    </script>

</head>
<body>
    <form id="wf_cliente_busqueda" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table summary="Busqueda" class="tblbusca">
            <caption>
                Gestionar Clientes</caption>
            <tbody>
                <tr>
                    <th style="width:150px" >
                        Nombre Cliente
                    </th>
                    <td>
                        <input type="text" id="txtTX_CLIENTE" formato="buscar" maxlength="100" class="validate[required] text-input"
                            runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2" align="center">
                        <a href="#" onclick="pAgregarCliente(this,0,1);" class="btnNormal"><span class="add">
                            Nuevo</span></a>&nbsp;<a href="#" onclick="pBuscarCliente();" class="btnNormal"> <span
                                class="search">Buscar</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" EnableViewState="false" ID="rptCLIENTE">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Nombre del Cliente
                            </th>
                            <th>
                                Usuario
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
                                    <%#Eval("ID_CLIENTE")%>
                            </td>
                            <td>
                                <%#Eval("TX_NOMBRE")%>&nbsp;<%#Eval("TX_APELLIDO_P")%>&nbsp;<%#Eval("TX_APELLIDO_M")%>
                            </td>
                            <td>
                                <%#Eval("TX_USUARIO")%>
                            </td>
                            <td>
                                <a href="#" onclick="pAgregarCliente(this,<%#Eval("ID_CLIENTE")%>,2);" class="btnGrilla">
                                    <span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminaCliente(<%#Eval("ID_CLIENTE")%>);" class="btnGrilla"><span
                                    class="delete">Eliminar</span></a>
                            </td>
                            <td>
                                <a class="btnGrilla" onclick="pMuestaCBOEstado(this,<%# Eval("ID_EST_REG") %>);"><span
                                    class="e<%# Eval("ID_EST_REG") %>">
                                    <%#If(Eval("ID_EST_REG") = 1, "ACTIVO", "INACTIVO")%></span></a>
                                <select style="display: none;" onchange="pCambiaEstado(<%#Eval("ID_CLIENTE")%>,this,1)"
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
