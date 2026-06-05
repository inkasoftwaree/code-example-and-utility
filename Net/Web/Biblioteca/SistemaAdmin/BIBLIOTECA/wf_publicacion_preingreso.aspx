<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_publicacion_preingreso.aspx.vb"
    Inherits="Biblioteca.wf_publicacion_preingreso" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Publicacion Periodica</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/cssTab.css" type="text/css" rel="stylesheet" media="all" />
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

        $(function() {
            pAutocomplete($("#txtTX_AUTOR"), $("#ulAUTOR"), "ConsultasJSON.aspx", "AUTOR", 1);
            $("#wf_publicacion_preingreso").validationEngine({ promptPosition: "topLeft", scroll: false });
        });


        function pGrabarPublicacion(obj) {
            if ($("#wf_publicacion_preingreso").validationEngine('validate') == true) {
                $("#hdnAUTOR").val(pGetItems($("#ulAUTOR")));
                $("#hdnBANDERA").val('GRABA');
                obj.disabled = true;
                refresh();
            }
        }


        function refresh() { $("#wf_publicacion_preingreso").submit(); };
    </script>

</head>
<body>
    <form id="wf_publicacion_preingreso" method="post" runat="server">
    <ul id="tabmenu">
        <li><a runat="server" id="liMATERIAL_MONOGRAFICO" href="#" onclick="pAgregarMaterialSeguimiento(this,$('#hdnID_SEGUIMIENTO').val(),0,0,1,1,1);">
            Material Monografico</a></li>
        <li><a class="active" href="#">Publicación Periodica</a></li>
        <li><a runat="server" id="liBUSCAR" href="#" onclick="pAgregarMaterialSeguimiento(this,$('#hdnID_SEGUIMIENTO').val(),0,0,0,1,1);">
            Buscar Existente</a></li>
    </ul>
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Pre Ingreso de Publicacion Periodica</caption>
            <tbody>
                <tr>
                    <th style="width: 20%;">
                        Titulo<sup>*</sup>
                    </th>
                    <td formato="Titulo de la Publicación" width="80%">
                        <textarea maxlength="500" cols="0" rows="0" class="validate[required]" id="txtTX_TITULO"
                            runat="server"></textarea>
                    </td>
                </tr>
                <tr>
                    <th width="15%">
                        Periodicidad
                    </th>
                    <td valign="top" align="left" width="80%">
                        <select id="cboAPARICION" runat="server">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        <a href="#" onclick="pAgregarAutor(this,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a>Editor
                    </th>
                    <td>
                        <ul runat="server" id="ulAUTOR" class="tagit">
                        </ul>
                        <input runat="server" id="txtTX_AUTOR" formato="autocompleta" maxlength="100" />
                        <input id="hdnAUTOR" type="hidden" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2">
                    <a href="#" onclick="pGrabarPublicacion(this);" class="btnNormal"><span class="save">Grabar</span></a><a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnID_SEGUIMIENTO" type="hidden" runat="server" />
    <input id="hdnID_SEGUIMIENTO_DETALLE" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    </form>
</body>
</html>
