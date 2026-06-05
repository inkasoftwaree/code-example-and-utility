<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_articulo.aspx.vb" Inherits="Biblioteca.wf_articulo" %>

<%@ Register src="Controles/ucCargarArchivo.ascx" tagname="ucCargarArchivo" tagprefix="uc1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Material Articulo</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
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

    <script src="JSCript/JQuery/jquery_maskedinput.js" type="text/javascript"></script>

    <link href="JSCript/JQuery/css/ui_datepicker.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/ui_datepicker.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/ui_datepicker-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>
<script src="JSCript/JQuery/jquery_superbox.js" type="text/javascript"></script>
<link href="JSCript/JQuery/css/jquery_superbox.css" type="text/css" rel="stylesheet" />
    <script type="text/javascript">
        $(function() {
            pAutocomplete($("#txtTX_EDITORIAL"), $("#ulEDITORIAL"), "ConsultasJSON.aspx", "EDITORIAL", 1);
            pAutocomplete($("#txtTX_AUTOR"), $("#ulAUTOR"), "ConsultasJSON.aspx", "AUTOR", 2);
            pAutocomplete($("#txtTX_DESCRIPTOR"), $("#ulDESCRIPTOR"), "ConsultasJSON.aspx", "DESCRIPTOR", 2);
            pAutocomplete($("#txtTX_FUENTE"), $("#ulFUENTE"), "ConsultasJSON.aspx", "FUENTE", 1, "pMostrarFuente");
            $("#wf_articulo").validationEngine({ promptPosition: "topLeft", scroll: false });
        });


        function pGrabaMaterial(obj) {
            if ($("#wf_articulo").validationEngine('validate') == true) {
                $("#hdnEDITORIAL").val(pGetItems($("#ulEDITORIAL")));
                $("#hdnAUTOR").val(pGetItems($("#ulAUTOR")));
                $("#hdnDESCRIPTOR").val(pGetItems($("#ulDESCRIPTOR")));
                $("#hdnFUENTE").val(pGetItems($("#ulFUENTE")));
                $("#hdnBANDERA").val('GRABA');
                obj.disabled = true;
                refresh();
            }
        }


        function pMostrarFuente(item) {
            $.ajaxSetup({ cache: false });
            $.getJSON("ConsultasJSON.aspx", { featureClass: 'FUENTEXID', name_startsWith: item.value },
                    function(data) {
                        var TX_TBL = "<table class=tblform>" +
                                "<tr>" +
                                    "<th>Tipo fuente</th>" +
                                    "<td>" + fNull(data.TX_TIPO_FUENTE) + "</td>" +
                                "</tr>" +
                                 "<tr>" +
                                    "<th>Web</th>" +
                                    "<td>" + fNull(data.TX_URL) + "</td>" +
                                "</tr>" +
                            "</table>"
                        $("#spaFUENTE").html(TX_TBL);
                    });
        }

        function pBorrarFuente() {
            $("#spaFUENTE").html("");
        }
        function refresh() { $("#wf_articulo").submit(); };

    </script>

</head>
<body>
    <form defaultfocus="txtTX_TITULO" id="wf_articulo" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Mantenimiento de Articulos</caption>
            <tbody>
                <tr>
                    <th>
                        <b>Titulo</b><sup>*</sup>
                    </th>
                    <td colspan="2">
                        <textarea cols="70" rows="32" runat="server" maxlength="500" class="validate[required]"
                            id="txtTX_TITULO"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                        <a href="#" onclick="pAgregarAutor(this,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a><b>Autor</b>
                    </th>
                    <td class="ui-widget" colspan="2">
                        <ul runat="server" id="ulAUTOR" class="tagit">
                        </ul>
                        <input runat="server" id="txtTX_AUTOR" formato="autocompleta" maxlength="100" />
                        <input id="hdnAUTOR" type="hidden" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th rowspan="3">
                        <a href="#" onclick="pAgregarFuente(this,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a><b>Fuente Periodistica</b>
                    </th>
                    <th>
                        Nombre
                    </th>
                    <td class="ui-widget">
                        <ul function="pBorrarFuente" runat="server" id="ulFUENTE" class="tagit">
                        </ul>
                        <span runat="server" id="spaFUENTE"></span>
                        <input runat="server" id="txtTX_FUENTE" formato="autocompleta" maxlength="100" />
                        <input id="hdnFUENTE" type="hidden" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Sección periodistica
                    </th>
                    <td>
                        <select runat="server" id="cboSECCION">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        Web(URL) Articulo
                    </th>
                    <td>
                        <textarea rows="0" cols="0" maxlength="250" runat="server" id="txtTX_URL"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>Fecha de publicación</b>
                    </th>
                    <td colspan="2">
                        <input type="text" id="txtFE_PUBLICACION" runat="server" formato="fecha" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>Paginas</b>
                    </th>
                    <td colspan="2">
                        <input type="text" id="txtNU_PAGINA_INI" runat="server" maxlength="4" formato="numero" /><label>al</label><input
                            type="text" id="txtNU_PAGINA_fin" runat="server" maxlength="4" formato="numero" />
                    </td>
                </tr>
                <tr>
                    <th rowspan="3">
                        <b>Pie de Imprenta</b>
                    </th>
                    <th style="width: 95px;">
                        a.&nbsp;Ciudad
                    </th>
                    <td>
                        <textarea cols="0" rows="0" runat="server" id="txtCiudad" maxlength="80"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                    <a href="#" onclick="pAgregarEditorial(this,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a>b.&nbsp;Editorial
                     
                    </th>
                    <td>
                        <ul runat="server" id="ulEDITORIAL" class="tagit">
                        </ul>
                        <input id="hdnEDITORIAL" type="hidden" runat="server" />
                        <input runat="server" id="txtTX_EDITORIAL" formato="autocompleta" maxlength="100" />
                    </td>
                </tr>
                <tr>
                    <th>
                        c.&nbsp;Año
                    </th>
                    <td>
                        <input id="txtAnoPieImprenta" type="text" maxlength="15" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <a href="#" onclick="pAgregarDescriptor(this,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a><b>Descriptores</b>
                    </th>
                    <td colspan="2">
                        <ul runat="server" id="ulDESCRIPTOR" class="tagit">
                        </ul>
                        <input id="hdnDESCRIPTOR" type="hidden" runat="server" />
                        <input runat="server" id="txtTX_DESCRIPTOR" formato="autocompleta" maxlength="100" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>Resumen</b>
                    </th>
                    <td colspan="2">
                        <div>
                            <textarea cols="0" rows="0" maxlength="1090" runat="server" id="txtTX_RESUMEN"></textarea>
                        </div>
                    </td>
                </tr>
                <tr runat="server" id="trArchivoAdjunto" >
                    <th>
                        Archivo Adjunto
                    </th>
                    <td colspan="2">
                        <uc1:ucCargarArchivo ID="ucCargarArchivo1" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="3">
                        <a href="#" onclick="pGrabaMaterial(this);" class="btnNormal"><span class="save">Grabar</span></a>
                        <a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
