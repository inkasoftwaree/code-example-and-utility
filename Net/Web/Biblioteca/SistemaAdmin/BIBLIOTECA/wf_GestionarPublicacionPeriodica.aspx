<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_GestionarPublicacionPeriodica.aspx.vb"
    Inherits="Biblioteca.wf_GestionarPublicacionPeriodica" %>

<%@ Import Namespace="UTILITARIO.Funciones" %>
<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Gestionar Publicación Periodica</title>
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
            $("#<%=chkRANGO.ClientID%>,#<%=chkUBICACION.ClientID%>").bind("click", function() {

                if ($("#<%=chkRANGO.ClientID%>").is(":checked")) {
                    $("#<%=divRANGO_CODIGO.ClientID%>").css("display", "block");
                } else {
                    $("#<%=divRANGO_CODIGO.ClientID%>").css("display", "none");
                }

                if ($("#<%=chkUBICACION.ClientID%>").is(":checked")) {
                    $("#<%=cboUBICACION.ClientID%>").css("display", "block");
                } else {
                    $("#<%=cboUBICACION.ClientID%>").css("display", "none");
                }
            });
        });

        function pBuscarLibro(obj) {
            $(obj).attr("disabled", "true");
            $("#<%=hdnBANDERA.ClientID%>").val("BUSCA");
            refresh();
        }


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


        function Oculta(obj, QT_) {
            if (QT_ == 0) {
                $(obj).css("display", "none");
            }
        }

        function showDetails(p_divName, p_img) {
            if ($("#" + p_divName).css("display") == "block") {
                $("#" + p_divName).css("display", "none");

                $(p_img).attr("src", "images/9/TreeExpand.gif");
            }
            else {
                $("#" + p_divName).css("display", "block");

                $(p_img).attr("src", "images/9/TreeCollapse.gif");
            }
        }

        function refresh() { $("#wf_GestionarPublicacionPeriodica").submit(); }
    </script>

</head>
<body>
    <form id="wf_GestionarPublicacionPeriodica" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table summary="Busqueda" class="tblbusca">
            <caption>
               Gestionar Publicación Periodica</caption>
            <tr>
                <th rowspan="3" width="95px">
                    <b>Buscar por ...</b>
                </th>
            </tr>
            <tr>
                <th style="width: 120px">
                    <input type="checkbox" id="chkRANGO" runat="server" />Rango de Codigo
                </th>
                <td>
                    <div style="display: none;" runat="server" id="divRANGO_CODIGO">
                        <label>
                            del</label>
                        <input type="text" maxlength="5" formato="numero" id="txtID_MATERIAL_INICIAL" runat="server" />
                        <label>
                            al</label>
                        <input type="text" maxlength="5" id="txtID_MATERIAL_FINAL" formato="numero" runat="server" />
                    </div>
                </td>
            </tr>
            <tr>
                <th>
                    <input type="checkbox" id="chkUBICACION" runat="server" />Ubicación
                </th>
                <td>
                    <select style="display: none;" id="cboUBICACION" runat="server">
                    </select>
                </td>
            </tr>
            <tr>
                <th>
                    <b>Criterio</b>
                </th>
                <td colspan="2">
                    <select runat="server" id="cboOPCION">
                        <option value="1" >Titulo</option>
                        <option value="2">Autor</option>
                        <option value="3">Descriptor</option>                        
                        <option value="7">Todos los campos</option>
                    </select>
                    <input type="text" id="txtBUSCA" maxlength="100" formato="buscar" onkeypress="pkeyAcepta();"
                        runat="server" />
                </td>
            </tr>
            <tfoot>
                <tr>
                    <td colspan="3" align="center">
                        <a href="#" onclick="pAgregarMaterial(this, 3, 0, 1);" class="btnNormal"><span class="add">
                            Nuevo</span></a>&nbsp; <a href="#" onclick="pBuscarLibro(this);" class="btnNormal"><span
                                class="search">Buscar</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" ID="rptMATERIAL">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th colspan="2">
                                ID
                            </th>
                            <th>
                                Ingreso
                            </th>
                            <th>
                                Titulo
                            </th>
                            <th>
                                Editor
                            </th>
                            <th colspan="2">
                                Adquisiciones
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
                                <a href="#" title="Preliminar Libro" onclick="pPreviewMaterial(this, <%#Eval("ID_TIPO_MATERIAL")%>, <%#Eval("ID_MATERIAL")%>);"
                                    class="btnGrilla"><span title="Preliminar Libro" class="search">
                                        <%# Eval("ID_MATERIAL")%></span></a>
                            </td>
                            <td>
                                <img alt="Expandir" style="cursor: pointer;" id='img_<%# Eval("ID_MATERIAL")%>' onload="Oculta(this,<%# Eval("QT_ADQUISICIONES")%>);"
                                    onclick="showDetails('div_<%# Eval("ID_MATERIAL")%>',this);" src="images/9/TreeExpand.gif"
                                    border="0" />
                            </td>
                            <td>
                                <%#Eval("FE_CRE")%>
                            </td>
                            <td>
                                <%#Eval("TX_TITULO_MATERIAL")%>
                            </td>
                            <td>
                                <%#Eval("PUB_PERIODICA_TX_EDITOR")%>
                            </td>
                            <td title="Cantidad de Adquisiciones" class="numero">
                                <%#Eval("QT_ADQUISICIONES")%>
                            </td>
                            <td>
                                <a href="#" title="Agregar Adquisición" onclick="pAgregarAdquisicion(this, <%#Eval("ID_MATERIAL")%>, 3, 0, 1);"
                                    class="btnGrilla"><span title="Agregar Adquisición" class="add">Agregar</span></a>
                            </td>
                            <td>
                                <a href="#" title="Editar Libro" onclick="pAgregarMaterial(this, <%#Eval("ID_TIPO_MATERIAL")%>, <%#Eval("ID_MATERIAL")%>, 2);"
                                    class="btnGrilla"><span title="Editar Libro" class="edit">&nbsp;</span></a>
                            </td>
                            <td>
                                <a class="btnGrilla" onclick="pMuestaCBOEstado(this,<%# Eval("ID_EST_REG") %>);"><span
                                    class="e<%# Eval("ID_EST_REG") %>">
                                    <%#If(Eval("ID_EST_REG") = 1, "ACTIVO", "INACTIVO")%></span></a>
                                <select style="display: none;" onchange="pCambiaEstado(<%#Eval("ID_MATERIAL")%>,this,1)"
                                    id="cboESTADO">
                                    <option value="1">Activo</option>
                                    <option value="0">Inactivo</option>
                                    <option value="-1">&laquo;&laquo; Cancelar</option>
                                </select>
                            </td>
                            <td>
                                <a href="#" title="Eliminar Libro" onclick="pEliminarMaterial(<%# Eval("ID_TIPO_MATERIAL")%>,<%# Eval("ID_MATERIAL")%>,<%#Eval("ID_ANALITICO")%>);"
                                    class="btnGrilla"><span title="Eliminar Libro" class="delete">&nbsp;</span></a>
                            </td>
                        </tr>
                        <tr>
                            <td colspan="2">
                            </td>
                            <td colspan="8">
                                <div style="display: none;" id='div_<%# Eval("ID_MATERIAL")%>'>
                                    <table class="tblSubGrilla">
                                        <caption>
                                            Listado de adquisiciónes</caption>
                                        <asp:Repeater runat="server" DataSource='<%# fCargarAdquisiciones(Eval("ID_MATERIAL"))%>'
                                            ID="rptADQUISICION">
                                            <HeaderTemplate>
                                                <thead>
                                                    <tr>
                                                        <th>
                                                            ID
                                                        </th>
                                                        <th>
                                                            Número
                                                        </th>
                                                        <th>
                                                            Volumen
                                                        </th>
                                                        <th>
                                                            Año
                                                        </th>
                                                        <th>
                                                            Periodo
                                                        </th>
                                                        <th>
                                                            Fecha
                                                        </th>
                                                        <th>
                                                            Forma Ingreso
                                                        </th>
                                                        <th>
                                                            Ubicación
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
                                                            <%#Eval("ID_ADQUISICION")%>
                                                        </td>
                                                        <td class="numero">
                                                            <%#fCerosIzquierda(Eval("NU_ADQUISICION"), QT_CEROS_ADQUISICION)%>
                                                        </td>
                                                        <td>
                                                            <%#Eval("TX_VOLUMEN")%>
                                                        </td>
                                                        <td>
                                                            <%#Eval("TX_ANO")%>
                                                        </td>
                                                        <td>
                                                            <%#Eval("TX_PERIODO")%>
                                                        </td>
                                                        <td>
                                                            <%#Fecha(Eval("FE_ADQUISICION"))%>
                                                        </td>
                                                        <td>
                                                            <%#Eval("TX_FORMA_INGRESO")%>
                                                        </td>
                                                        <td>
                                                            <%#Eval("TX_UBICACION")%>
                                                        </td>
                                                        <td>
                                                            <a href="#" onclick="pAgregarAdquisicion(this,<%#Eval("ID_MATERIAL")%>,3,<%#Eval("ID_ADQUISICION")%>, 2);"
                                                                class="btnGrilla"><span class="edit">&nbsp;</span></a>
                                                        </td>
                                                    </tr>
                                                </tbody>
                                            </ItemTemplate>
                                        </asp:Repeater>
                                    </table>
                                </div>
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
