<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_descriptor_busqueda.aspx.vb"
    Inherits="Biblioteca.wf_descriptor_busqueda" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Gesion de Descriptores</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_maskedinput.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        function pEliminarDescriptor(ID_DESCRIPTOR) {
            if (confirm('¿Esta seguro desea eliminar el Descriptor?')) {
                $("#hdnBANDERA").val('ELIMINA');
                $("#hdnCODIGO").val(ID_DESCRIPTOR);
                refresh();
            }
        }

        function p_key_Acepta() {
            if (event.keyCode == 13 && $('#btnBuscar').attr("disabled") == false) {
                pBuscarDescriptor();
            }
        }

        function pBuscarDescriptor() {
            $('#btn_buscar').attr("disabled") == true;
            $("#hdnBANDERA").val('BUSCA');
            refresh();
        }

        function pExportarDescriptor(obj) {
            $(obj).openWin({
                ancho: 100,
                alto: 150,
                centrado: true,
                url: "wf_descriptor_xls.aspx",
                parametros: "TX_DESCRIPTOR=" + $("#txtTX_DESCRIPTOR").val(),
                nombre: "Descriptor"
            });
        }

        function refresh() { $("#wf_descriptor_busqueda").submit(); }

        function p_Bucar_Material(id_descriptor) {
            window.top.location.href = 'frm_Buscar_Material.aspx?fl_opcion=DESCRIPTOR&id_descriptor=' + id_descriptor;
        }			
			
    </script>

</head>
<body>
    <form defaultfocus="txtTX_DESCRIPTOR" id="wf_descriptor_busqueda" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table summary="Busqueda" class="tblbusca">
            <caption>
                Gestión Descriptores</caption>
            <tbody>
                <tr>
                    <th style="width: 15%">
                        Descriptor
                    </th>
                    <td>
                        <input class="validate[required] text-input" type="text" id="txtTX_DESCRIPTOR" maxlength="100"
                            formato="buscar" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2" align="center">
                        <a href="#" onclick="pAgregarDescriptor(this,0,1);" class="btnNormal"><span class="add">
                            Nuevo</span></a><a href="#" onclick="pBuscarDescriptor();" class="btnNormal"> <span
                                class="search">Buscar</span></a><a href="#" onclick="pExportarDescriptor(this);"
                                    class="btnNormal"> <span class="excel">Exportar</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" ID="rptDESCRIPTOR">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Nombre Descriptor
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
                                    <%#Eval("ID_DESCRIPTOR")%>
                            </td>
                            <td>
                                <%#Eval("TX_DESCRIPTOR")%>
                            </td>
                            <td>
                                <a href="#" onclick="pAgregarDescriptor(this,<%#Eval("ID_DESCRIPTOR")%>,2);" class="btnGrilla">
                                    <span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminarDescriptor(<%#Eval("ID_DESCRIPTOR")%>);" class="btnGrilla">
                                    <span class="delete">Eliminar</span></a>
                            </td>
                            <td>
                                <a class="btnGrilla" onclick="pMuestaCBOEstado(this,<%# Eval("ID_EST_REG") %>);"><span
                                    class="e<%# Eval("ID_EST_REG") %>">
                                    <%#If(Eval("ID_EST_REG") = 1, "ACTIVO", "INACTIVO")%></span></a>
                                <select style="display: none;" onchange="pCambiaEstado(<%#Eval("ID_DESCRIPTOR")%>,this,1)"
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
