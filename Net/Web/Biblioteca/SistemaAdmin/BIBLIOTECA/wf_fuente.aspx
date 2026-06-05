<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_fuente.aspx.vb" Inherits="Biblioteca.wf_fuente" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mantenimiento Fuente Periodistica/title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery-ui.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui_core.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_widget.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_position.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        $(function() {
            $("#wf_fuente").validationEngine({ promptPosition: "topLeft", scroll: false });
        });

        function pGrabaFuente() {
            if ($("#wf_fuente").validationEngine('validate') == true) {
                $("#hdnBANDERA").val('GRABA');
                $("#wf_fuente").submit();
            }
        }
    </script>

</head>
<body>
    <form id="wf_fuente" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Mantenimiento Fuente Periodistica</caption>
            <tbody>
                <tr>
                    <th>
                        Tipo Fuente
                    </th>
                    <td>
                        <select runat="server" id="cboFUENTE">
                            <option value="1" >Periodico</option>
                            <option value="1" >Pagina Web</option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <th style="width: 180px;">
                        Nombre Fuente
                    </th>
                    <td>
                        <input class="validate[required] text-input" runat="server" id="txtTX_FUENTE" maxlength="150" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Pagina WEB
                    </th>
                    <td>
                        <input runat="server" id="txtTX_URL" maxlength="250" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td style="text-align: center;" colspan="2">
                    <a href="#" onclick="pGrabaFuente();" class="btnNormal"><span class="save">Grabar</span></a><a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input type="hidden" id="hdnID_FUENTE" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
