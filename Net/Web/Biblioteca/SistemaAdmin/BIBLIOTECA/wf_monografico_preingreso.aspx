<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_monografico_preingreso.aspx.vb"
    Inherits="Biblioteca.wf_monografico_preingreso" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Material Monográfico</title>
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

    <script type="text/javascript">
        $(function() {
            pAutocomplete($("#txtTX_AUTOR"), $("#ulAUTOR"), "ConsultasJSON.aspx", "AUTOR", 2);
            $("#wf_monografico_preingreso").validationEngine({ promptPosition: "topLeft", scroll: false });
        });

        function pGrabaMaterial(obj) {
            if ($("#wf_monografico_preingreso").validationEngine('validate') == true) {
                $("#hdnAUTOR").val(pGetItems($("#ulAUTOR")));
                $("#hdnBANDERA").val('GRABA');
                obj.disabled = true;
                refresh();
            }
        }

        function refresh() { $("#wf_monografico_preingreso").submit(); };

    </script>

</head>
<body>
    <form defaultfocus="txtTX_TITULO" id="wf_monografico_preingreso" method="post" runat="server">
    <ul id="tabmenu">
        <li><a class="active" href="#">Material Monografico</a></li>
        <li><a runat="server" id="liPUBLICACION_PERIDODICA" href="#" onclick="pAgregarMaterialSeguimiento(this,$('#hdnID_SEGUIMIENTO').val(),0,0,3,1,1);">Publicación Periodica</a></li>
        <li><a runat="server" id="liBUSCAR" href="#" onclick="pAgregarMaterialSeguimiento(this,$('#hdnID_SEGUIMIENTO').val(),0,0,0,1,1);">Buscar Existente</a></li>
    </ul>
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Pre Ingreso Material Monografico</caption>
            <tbody>
                <tr>
                    <th style="width: 20%;">
                        <b>Titulo</b><sup>*</sup>
                    </th>
                    <td colspan="2">
                        <textarea cols="70" rows="32" runat="server" maxlength="500" class="validate[required]"
                            id="txtTX_TITULO"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                    <a href="#" onclick="pAgregarAutor(this,0,1);" class="btnNormal"><span class="add">
                            &nbsp;</span></a><b>Autor</b>
                    </th>
                    <td class="ui-widget" colspan="2">
                        <ul runat="server" id="ulAUTOR" class="tagit">
                        </ul>
                        <input runat="server" id="txtTX_AUTOR" formato="autocompleta" maxlength="100" />
                        <input id="hdnAUTOR" type="hidden" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Cantidad Ordenada
                    </th>
                    <td>
                        <input maxlength="5" id="txtNU_CANTIDAD_ORDENADA"
                            formato="numero" type="text" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="3">
                    <a href="#" onclick="pGrabaMaterial(this);" class="btnNormal"><span class="save">Grabar</span></a><a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnID_SEGUIMIENTO" type="hidden" runat="server" />
    <input id="hdnID_SEGUIMIENTO_DETALLE" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
