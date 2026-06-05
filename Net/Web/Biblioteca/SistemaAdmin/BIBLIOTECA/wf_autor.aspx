<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_autor.aspx.vb" Inherits="Biblioteca.wf_autor" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mantenimiento de Autor</title>
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_maskedinput.js" type="text/javascript"></script>

   <link href="JSCript/JQuery/css/ui_datepicker.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/ui_datepicker.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/ui_datepicker-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        $(function() {
            $("#wf_autor").validationEngine({ promptPosition: "topLeft", scroll: false });

        });

        function pGrabaAutor() {
            if ($("#wf_autor").validationEngine('validate') == true) {
                $("#hdnBANDERA").val('GRABA');
                $("#wf_autor").submit();
            }
        }
		
    </script>

</head>
<body>
    <form id="wf_autor" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Mantenimiento Autor</caption>
            <tbody>
                <tr>
                    <th style="width: 180px;">
                        Tipo Autor
                    </th>
                    <td>
                        <select runat="server" id="cbo_tipo_autor" class="select">
                            <option value="1" selected="true">Persona</option>
                            <option value="2">Entidad</option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        Nombre Autor<sup>*</sup>
                    </th>
                    <td>
                        <input class="validate[required] text-input" runat="server" id="txtTX_AUTOR" maxlength="150"
                            />
                    </td>
                </tr>
                <tr>
                    <th>
                        Fecha de Nacimiento
                    </th>
                    <td>
                        <input runat="server" formato="fecha" id="txtFE_NACIMIENTO" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Pagina Web
                    </th>
                    <td>
                        <input runat="server" id="txt_TX_URL" maxlength="250" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Comentario
                    </th>
                    <td>
                        <textarea cols="0" rows="0" maxlength="150" formato="Comentario"
                            runat="server" id="txtTX_COMENTARIO"></textarea>
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td style="text-align: center;" colspan="2">
                    <a href="#" onclick="pGrabaAutor();" class="btnNormal"><span class="save">Grabar</span></a><a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input type="hidden" id="hdnID_AUTOR" runat="server" />
    <input type="hidden" id="hdnBANDERA" runat="server" />
    </form>
</body>
</html>
