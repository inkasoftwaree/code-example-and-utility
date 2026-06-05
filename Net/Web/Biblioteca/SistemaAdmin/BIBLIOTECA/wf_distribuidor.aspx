<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_distribuidor.aspx.vb"
    Inherits="Biblioteca.wf_distribuidor" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mantenimiento de Distribuidores</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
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
            $("#wf_distribuidor").validationEngine({ promptPosition: "topLeft", scroll: false });
            pAutocomplete($("#txtTX_PAIS"), $("#ulPAIS"), "ConsultasJSON.aspx", "PAIS", 1);
        });

        function pGrabaDistribuidor() {
            if ($("#wf_distribuidor").validationEngine('validate') == true) {
                $("#hdnBANDERA").val('GRABA');
                $("#hdnPAIS").val(pGetItems($("#ulPAIS")));
                $("#wf_distribuidor").submit();
            }
        }
			
    </script>

</head>
<body>
    <form id="wf_distribuidor" defaultfocus="txtTX_DISTRIBUIDOR" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Mantenimiento Distribuidores</caption>
            <tbody>
                <tr>
                    <th style="width: 20%">
                        Distribuidor
                    </th>
                    <td>
                        <input class="validate[required] text-input" id="txtTX_DISTRIBUIDOR" maxlength="150"
                            runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <a href="#" onclick="pAgregarTipo(this,11,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a>Pais
                    </th>
                    <td>
                        <ul runat="server" id="ulPAIS" class="tagit">
                        </ul>
                        <input id="hdnPAIS" type="hidden" runat="server" />
                        <input runat="server" id="txtTX_PAIS" formato="autocompleta" maxlength="100" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Ciudad
                    </th>
                    <td>
                        <input runat="server" id="txtTX_CIUDAD" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Pagina Web
                    </th>
                    <td>
                        <input runat="server" id="txtTX_URL" maxlength="250" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Dirección
                    </th>
                    <td>
                        <input runat="server" id="txtTX_DIRECCION" maxlength="250" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Comentario
                    </th>
                    <td>
                        <textarea maxlength="250" cols="0" rows="0" runat="server" id="txtTX_COMENTARIO"></textarea>
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td style="text-align: center;" colspan="2">
                        <a href="#" onclick="pGrabaDistribuidor();" class="btnNormal"><span class="save">Grabar</span></a><a
                            href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input type="hidden" id="hdnID_DISTRIBUIDOR" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
