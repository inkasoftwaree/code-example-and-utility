<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_publicacion_preview.aspx.vb"
    Inherits="Biblioteca.wf_publicacion_preview" %>

<%@ Import Namespace="UTILITARIO.Funciones" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mantenimiento Publicación Periodica</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery-ui.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui_core.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_widget.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_position.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_autocomplete.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <style type="text/css">
        .ui-autocomplete-loading
        {
            background: white url('images/ui-anim_basic_16x16.gif') right center no-repeat;
        }
    </style>

    <script type="text/javascript">

        function pEditarMaterial() {
            var ID_MATERIAL = $("#hdnID_MATERIAL").val();
            window.top.location.href = "wf_publicacion.aspx?ID_MATERIAL=" + ID_MATERIAL + "&estadoPag=2";
        }

        function pEliminaAnalisisPublicacion(ID_ANALITICO) {
            if (confirm("Esta seguro(a) de eliminar el Analisis de la Publicación?")) {
                $("#hdnBANDERA").val('ELIMINAANALISISPUBLICACION');
                $("#hdnCODIGO").val(ID_ANALITICO);
                refresh();
            }
        }

        function pEliminaPeriodicidad(ID_ADQUISICION) {
            if (confirm("Esta seguro(a) de eliminar la Periodicidad?")) {
                $("#hdnBANDERA").val('ELIMINAPERIODICIDAD');
                $("#hdnCODIGO").val(ID_ADQUISICION);
                refresh();
            }
        }


        function pAgregarAnalisisPublicacion(obj, ID_ANALITICO, ID_ADQUISICION, estadoPag) {
            var ID_MATERIAL = $("#hdnID_MATERIAL").val()
            $(obj).openWin({
                ancho: 700,
                alto: 490,
                centrado: true,
                url: "frm_Analitico_Publicacion.aspx",
                parametros: "ID_ANALITICO=" + ID_ANALITICO + "&ID_MATERIAL=" + ID_MATERIAL + "&ID_ADQUISICION=" + ID_ADQUISICION + "&estadoPag=" + estadoPag,
                nombre: "Analitico"
            });
        }



        function refresh() { $("#wf_publicacion_preview").submit(); };

    </script>

</head>
<body>
    <form id="wf_publicacion_preview" method="post" runat="server">
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Mantenimiento Publicación Periodica
            </caption>
            <thead>
                <tr>
                    <th colspan="2">
                        <label id="lblID" runat="server">
                        </label>
                    </th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <th>
                        Titulo
                    </th>
                    <td width="80%">
                        <label id="lblTitulo" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Lugar
                    </th>
                    <td>
                        <label id="lblLugar" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Periodicidad
                    </th>
                    <td>
                        <label id="lblAparicion" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Editor
                    </th>
                    <td>
                        <label id="lblEditorial" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        ISSN
                    </th>
                    <td>
                        <label id="lblISSN" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Descriptor
                    </th>
                    <td>
                        <label id="lblDescriptores" runat="server">
                        </label>
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2">
                        <a href="#" onclick="pEditarMaterial();" class="btnNormal"><span class="edit">Editar</span></a>
                        <a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <hr />
        <table class="tblGrilla">
            <caption>
                Listado de Adquisiciónes</caption>
            <asp:Repeater ID="rptADQUISICION" EnableViewState="false" runat="server">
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
                                Fecha
                            </th>
                            <th>
                                Periodo
                            </th>
                            <th>
                                Forma Ingreso
                            </th>
                            <th>
                                Ubicación
                            </th>
                            <th>
                            </th>
                            <th>
                            </th>
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tr>
                        <td class="id">
                            <%#Eval("ID_ADQUISICION")%>
                        </td>
                        <td class="numero" >
                            <%#fCerosIzquierda(Eval("NU_ADQUISICION"), QT_CEROS_ADQUISICION)%>
                        </td>
                        <td>
                            <%#Eval("TX_VOLUMEN")%>
                        </td>
                        <td>
                            <%#Eval("TX_ANO")%>
                        </td>
                        <td>
                            <%#UTILITARIO.Funciones.Fecha(Eval("FE_ADQUISICION"))%>
                        </td>
                        <td>
                            <%#Eval("TX_PERIODO")%>
                        </td>
                        <td>
                            <%#Eval("TX_FORMA_INGRESO")%>
                        </td>
                        <td>
                            <%#Eval("TX_UBICACION")%>
                        </td>
                        <td>
                            <a href="#" onclick="pAgregarAdquisicion(this,$('#hdnID_MATERIAL').val(),3,<%#Eval("ID_ADQUISICION")%>,0,0,2);"
                                class="btnGrilla"><span class="edit">&nbsp;</span></a>
                        </td>
                        <td>
                            <a href="#" onclick="pEliminaPeriodicidad(<%#Eval("ID_ADQUISICION")%>);" class="btnGrilla">
                                <span class="delete">&nbsp;</span></a>
                        </td>
                    </tr>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        <uc1:Pager ID="Pager1" runat="server" />
    </div>
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnID_TIPO_MATERIAL" type="hidden" runat="server" />
    <input type="hidden" id="hdnBANDERA" runat="server" />
    <input type="hidden" id="hdnCODIGO" runat="server" />
    </form>
</body>
</html>
