<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="frm_Analitico.aspx.vb"
    Inherits="Biblioteca.frm_Analitico" %>

<%@ Register Src="Controles/ucEtiquetaMaterial.ascx" TagName="ucEtiquetaMaterial"
    TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Análisis de Material Monográfico</title>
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

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <style type="text/css">
        .ui-autocomplete-loading
        {
            background: white url('images/ui-anim_basic_16x16.gif') right center no-repeat;
        }
    </style>

    <script type="text/javascript">

        $(function() {
            $("#frm_Analitico").validationEngine({ promptPosition: "topLeft", scroll: false });
            pAutocomplete($("#txtTX_AUTOR"), $("#ulAUTOR"), "ConsultasJSON.aspx", "AUTOR", 2);
            pAutocomplete($("#txtTX_DESCRIPTOR"), $("#ulDESCRIPTOR"), "ConsultasJSON.aspx", "DESCRIPTOR", 2);
        });

        function pGrabaAnalitico() {
            if ($("#frm_Analitico").validationEngine('validate') == true) {
                $("#hdnAUTOR").val(pGetItems($("#ulAUTOR")));
                $("#hdnDESCRIPTOR").val(pGetItems($("#ulDESCRIPTOR")));
                $("#hdnBANDERA").val('GRABA');
                $('#btnRegistrar').attr("disabled", true);
                refresh();
            }
        }


        function refresh() { $("#frm_Analitico").submit(); };
    </script>

</head>
<body>
    <form id="frm_Analitico" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Analisis Monográfico</caption>
            <tbody>
                <tr>
                    <th style="width: 120px">
                        Titulo
                    </th>
                    <td>
                        <textarea class="validate[required]" cols="0" maxlength="500" rows="0" runat="server"
                            id="txtTX_TITULO"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                     <a href="#" onclick="pAgregarAutor(this,0,1);" class="btnNormal"><span class="add">
                            &nbsp;</span></a>Autor
                    </th>
                    <td>
                        <ul runat="server" id="ulAUTOR" class="tagit">
                        </ul>
                        <input runat="server" id="txtTX_AUTOR" formato="autocompleta" maxlength="100" />
                        <input id="hdnAUTOR" type="hidden" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Páginas
                    </th>
                    <td>
                        del
                        <input id="txtNumeroPagina1" maxlength="4" type="text" formato="numero" runat="server" />&nbsp;
                        al&nbsp;
                        <input id="txtNumeroPagina2" formato="numero" type="text" maxlength="4" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                    <a href="#" onclick="pAgregarDescriptor(this,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a>Descriptores
                    </th>
                    <td>
                        <ul runat="server" id="ulDESCRIPTOR" class="tagit">
                        </ul>
                        <input id="hdnDESCRIPTOR" type="hidden" runat="server" />
                        <input runat="server" id="txtTX_DESCRIPTOR" maxlength="100" formato="autocompleta" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Resumen
                    </th>
                    <td>
                        <textarea maxlength="1000" rows="0" cols="0" runat="server" id="txtTX_RESUMEN"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                        EN
                    </th>
                    <td>
                        <uc1:ucEtiquetaMaterial ID="ucEtiquetaMaterial1" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2">
                        <a href="#" onclick="pGrabaAnalitico();" class="btnNormal"><span class="save">Grabar</span>
                        </a><a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnBANDERA" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnID_ANALITICO" type="hidden" runat="server" />
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    </form>
</body>
</html>
