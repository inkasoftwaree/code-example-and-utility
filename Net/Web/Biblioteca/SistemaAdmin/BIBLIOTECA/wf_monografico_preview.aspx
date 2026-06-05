<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_monografico_preview.aspx.vb"
    Inherits="Biblioteca.wf_monografico_preview" %>

<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc1" %>
<%@ Register Src="Controles/ucCargarArchivo.ascx" TagName="ucCargarArchivo" TagPrefix="uc2" %>
<%@ Import Namespace="UTILITARIO.Funciones" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mantenimiento Libro</title>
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

    <script src="JSCript/JQuery/jquery_superbox.js" type="text/javascript"></script>

    <link href="JSCript/JQuery/css/jquery_superbox.css" type="text/css" rel="stylesheet" />

    <script type="text/javascript">


        function pEditarMaterial() {
            var ID_MATERIAL = $("#hdnID_MATERIAL").val();
            window.top.location.href = "wf_monografico.aspx?ID_MATERIAL=" + ID_MATERIAL + "&estadoPag=2";
        }

        function pEliminaAnalisisMonografico(ID_ANALITICO) {
            if (confirm("Esta seguro(a) de eliminar el Analisis Monografico?")) {
                $("#hdnBANDERA").val('ELIMINAANALISISMONOGRAFICO');
                $("#hdnCODIGO").val(ID_ANALITICO);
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


        function pAgregarAnalisisMonografico(obj, ID_ANALITICO, estadoPag) {
            var ID_MATERIAL = $("#hdnID_MATERIAL").val()
            $(obj).openWin({
                ancho: 700,
                alto: 450,
                centrado: true,
                url: "frm_Analitico.aspx",
                parametros: "ID_ANALITICO=" + ID_ANALITICO + "&ID_MATERIAL=" + ID_MATERIAL + "&estadoPag=" + estadoPag,
                nombre: "Analitico"
            });
        }

        function pEliminaArchivo(ID_CARATULA) {
            if (confirm("Esta seguro(a) de eliminar el Archivo?")) {
                $("#hdnBANDERA").val('ELIMINARARCHIVO');
                $("#hdnCODIGO").val(ID_CARATULA);
                refresh();
            }
        }
        function refresh() { $("#wf_monografico_preview").submit(); };

        $(function() {
            $.superbox.settings = {
                boxId: "superbox", // Id attribute of the "superbox" element
                boxClasses: "", // Class of the "superbox" element
                overlayOpacity: .8, // Background opaqueness
                boxWidth: "600", // Default width of the box
                boxHeight: "400", // Default height of the box
                loadTxt: "Cargando...", // Loading text
                closeTxt: "Cerrar", // "Close" button text
                prevTxt: "Previous", // "Previous" button text
                nextTxt: "Next" // "Next" button text
            };
            $.superbox();
        });

    </script>

</head>
<body>
    <form id="wf_monografico_preview" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Mantenimiento Libro
            </caption>
            <thead>
                <tr>
                    <th colspan="7" align="center">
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
                    <td colspan="6">
                        <label id="lblTITULO" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Autor
                    </th>
                    <td colspan="6">
                        <label id="lblAUTOR" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Edición
                    </th>
                    <td colspan="6">
                        <label id="lblEDICION" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Descripción&nbsp;Física
                    </th>
                    <th>
                        a.&nbsp;Nro&nbsp;Paginas
                    </th>
                    <td>
                        <label id="lblNU_PAGINAS" runat="server">
                        </label>
                    </td>
                    <th>
                        b.&nbsp;Tomo
                    </th>
                    <td>
                        <label id="lblTOMO" runat="server">
                        </label>
                    </td>
                    <th>
                        c.&nbsp;Tipo&nbsp;de&nbsp;medio
                    </th>
                    <td>
                        <label id="lblTIPO_MEDIO" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th rowspan="2">
                        Pie&nbsp;de&nbsp;Imprenta
                    </th>
                    <th>
                        a.&nbsp;Ciudad
                    </th>
                    <td colspan="5">
                        <label id="lblCIUDAD" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        b.&nbsp;Editorial
                    </th>
                    <td colspan="3">
                        <label id="lblEDITORIAL" runat="server">
                        </label>
                    </td>
                    <th>
                        c.&nbsp;Año
                    </th>
                    <td>
                        <label id="lblPIE_ANO" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th rowspan="2">
                        Serie
                    </th>
                    <th>
                        a.&nbsp;Nombre&nbsp;de&nbsp;la&nbsp;colección
                    </th>
                    <td colspan="5">
                        <label id="lblNOMBRE_COLECCION" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        b.&nbsp;Numero&nbsp;ó&nbsp;Subserie
                    </th>
                    <td colspan="5">
                        <label id="lblSUB_SERIE" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Notas&nbsp;generales
                    </th>
                    <td colspan="5">
                        <label id="lblNOTAS_GENERALES" runat="server">
                        </label>
                    </td>
                    <th>
                        Archivos<a href="#" onclick="pAgregarArchivo(this,$('#hdnID_MATERIAL').val());" class="btnNormal"><span
                            class="add">&nbsp;</span></a>
                    </th>
                </tr>
                <tr>
                    <th>
                        ISBN
                    </th>
                    <td colspan="5">
                        <label id="lblISBN" runat="server">
                        </label>
                    </td>
                    <td style="vertical-align: top" rowspan="5">
                        <table class="tblForm">
                            <asp:Repeater runat="server" ID="rptARCHIVO">
                                <ItemTemplate>
                                    <tbody>
                                        <tr>
                                            <td>
                                                <%#Eval("TX_TIPO_ARCHIVO")%>
                                            </td>
                                            <td>
                                                <a runat='server' id='superbox' rel='superbox[image][500x200]' class='btnGrilla'
                                                    href='#'><span title='<%#Eval("TX_NOMBRE_ARCHIVO")%>' class='<%#Eval("TX_FORMATO")%>'>
                                                        <%#Eval("TX_NOMBRE_ARCHIVO")%>
                                                    </span></a>
                                            </td>
                                            <td>
                                                <a href="#" onclick="pEliminaArchivo(<%#Eval("ID_CARATULA")%>);" class="btnGrilla"><span
                                                    class="delete">&nbsp;</span></a>
                                            </td>
                                        </tr>
                                    </tbody>
                                </ItemTemplate>
                            </asp:Repeater>
                        </table>
                    </td>
                </tr>
                <tr>
                    <th>
                        ISSN
                    </th>
                    <td colspan="5">
                        <label id="lblISSN" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Descriptores
                    </th>
                    <td colspan="5">
                        <label id="lblDESCRIPTORES" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Idioma
                    </th>
                    <td valign="top" colspan="5">
                        <label id="lblIDIOMA" runat="server">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th style="vertical-align: top;">
                        Resumen
                    </th>
                    <td colspan="5" style="vertical-align: top;">
                        <label id="lblRESUMEN" runat="server">
                        </label>
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="7">
                        <a href="#" onclick="pEditarMaterial();" class="btnNormal"><span class="edit">Editar</span></a>
                        <!--<a href="#" onclick="pAgregarAnalisisMonografico(this,0,1);" class="btnNormal"><span
                            class="add">Nuevo&nbsp;Analisis&nbsp;Monográfico</span></a> -->
                        &nbsp;<a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <caption>
                Listado de adquisiciónes</caption>
            <asp:Repeater runat="server" ID="rptADQUISICION">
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
                                <%#Fecha(Eval("FE_ADQUISICION"))%>
                            </td>
                            <td>
                                <%#Eval("TX_FORMA_INGRESO")%>
                            </td>
                            <td>
                                <%#Eval("TX_UBICACION")%>
                            </td>
                            <td>
                                <a href="#" onclick="pAgregarAdquisicion(this, $('#hdnID_MATERIAL').val(), 1, <%#Eval("ID_ADQUISICION")%>, 2);"
                                    class="btnGrilla"><span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminaAdquisicion(<%#Eval("ID_ADQUISICION")%>);" class="btnGrilla">
                                    <span class="delete">Eliminar</span></a>
                            </td>
                        </tr>
                    </tbody>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        <uc1:Pager ID="Pager1" runat="server" />
        <!-- <hr />
        <table class="tblGrilla">
            <caption>
                Listado de Analisis Monográfico</caption>
            <asp:Repeater runat="server" ID="rptANALITICO">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Titulo
                            </th>
                            <th>
                                Autor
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
                            <td class="id">
                                <%#Eval("ID_ANALITICO")%>
                            </td>
                            <td>
                                <%#Eval("TX_TITULO_ANALITICO")%>
                            </td>
                            <td>
                                <%#Eval("TX_AUTOR_ANALITICO")%>
                            </td>
                            <td>
                                <a href="#" onclick="pAgregarAnalisisMonografico(this,<%#Eval("ID_ANALITICO")%>,2);"
                                    class="btnGrilla"><span class="edit">Editar</span></a>
                            </td>
                            <td>
                                <a href="#" onclick="pEliminaAnalisisMonografico(<%#Eval("ID_ANALITICO")%>);" class="btnGrilla">
                                    <span class="delete">Eliminar</span></a>
                            </td>
                        </tr>
                    </tbody>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        
        <uc1:Pager ID="Pager2" runat="server" />
        -->
    </div>
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnID_TIPO_MATERIAL" type="hidden" runat="server" />
    <input type="hidden" id="hdnBANDERA" runat="server" />
    <input type="hidden" id="hdnCODIGO" runat="server" />
    </form>
</body>
</html>
