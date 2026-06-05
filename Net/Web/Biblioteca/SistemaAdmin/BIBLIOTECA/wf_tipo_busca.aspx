<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_tipo_busca.aspx.vb"
    Inherits="Biblioteca.wf_tipo_busca" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Gestion de Maestros</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        function pBuscaTipo() {
            $("#hdnBANDERA").val('BUSCA');
            refresh();
        }

        function pEliminarTipo(ID_TIPO) {
            if (confirm("Esta seguro(a) de eliminar el registro?")) {
                $("#hdnBANDERA").val('ELIMINA');
                $("#hdnCODIGO").val(ID_TIPO);
                refresh();
            }
        }

        function refresh() { $("#wf_tipo_busca").submit(); }


        
    </script>

</head>
<body>
    <form defaultfocus="txtTX_TIPO" id="wf_tipo_busca" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table summary="Busqueda" class="tblbusca">
            <caption runat="server" id="capTITULO">
            </caption>
            <tbody>
                <tr>
                    <th style="width: 20%" runat="server" id="tdNombre">
                    </th>
                    <td>
                        <input formato="buscar" id="txtTX_TIPO" type="text" maxlength="100" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td style="text-align: center;" colspan="2">
                        <a href="#" onclick="pAgregarTipo(this,$('#hdnID_GRUPO').val(),0,1);" class="btnNormal">
                            <span class="add">Nuevo</span></a> <a href="#" onclick="pBuscaTipo();" class="btnNormal">
                                <span class="search">Buscar</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" ID="rptTIPO">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Nombre
                            </th>
                            <th>DEFAULT</th>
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
                            <td class="id">
                                <%#Eval("ID_TIPO")%>
                            </td>
                            <td>
                                <%#Eval("TX_TIPO")%>
                                <%#If(Eval("TX_SIGLA") Is Nothing, "", " - " & Eval("TX_SIGLA"))%>
                            </td>
                            <td>
                                <a id="lnk_default" class="btnGrilla" onclick="pMuestaCBOEstado(this,<%# Eval("FL_DEFAULT") %>);">
                                    <%#If(Eval("FL_DEFAULT").Equals("1"), "SI", "NO")%></a>
                                <select style="display: none;" onchange="pCambiaEstado(<%#Eval("ID_TIPO")%>,this,0)"
                                    id="cboDEFAULT">
                                    <option value="1">SI</option>
                                    <option value="0">NO</option>
                                    <option value="-1">&laquo;&laquo; Cancelar</option>
                                </select>
                            </td>
                            <td>
                                <a href="#" onclick="pAgregarTipo(this,$('#hdnID_GRUPO').val(),<%#Eval("ID_TIPO")%>,2);"
                                    class="btnGrilla"><span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminarTipo(<%#Eval("ID_TIPO")%>);" class="btnGrilla"><span
                                    class="delete">Eliminar</span></a>
                            </td>
                            <td>
                                <a class="btnGrilla" onclick="pMuestaCBOEstado(this,<%# Eval("ID_EST_REG") %>);"><span
                                    class="e<%# Eval("ID_EST_REG") %>">
                                    <%#If(Eval("ID_EST_REG") = 1, "ACTIVO", "INACTIVO")%></span></a>
                                <select style="display: none;" onchange="pCambiaEstado(<%#Eval("ID_TIPO")%>,this,1)"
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
    <input id="hdnID_GRUPO" type="hidden" runat="server" />
    </form>
</body>
</html>
