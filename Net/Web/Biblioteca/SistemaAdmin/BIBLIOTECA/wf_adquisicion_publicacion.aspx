<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_adquisicion_publicacion.aspx.vb"
    Inherits="Biblioteca.wf_adquisicion_publicacion" %>

<%@ Register Src="Controles/ucEtiquetaMaterial.ascx" TagName="ucEtiquetaMaterial"
    TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Gestionar Adquisición Publicación Periodica</title>
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />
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
            $("#wf_adquisicion_publicacion").validationEngine({ promptPosition: "topLeft", scroll: false });

        });

        function pGrabaAdquisicion() {
            if ($("#wf_adquisicion_publicacion").validationEngine('validate') == true) {
                $("#hdnBANDERA").val('GRABA');
                $("#wf_adquisicion_publicacion").submit();
            }
        }
		
    </script>

</head>
<body>
    <form id="wf_adquisicion_publicacion" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Gestionar Adquisición Publicación Periodica</caption>
            <tbody>
                <tr>
                    <th style="width: 130px;">
                        Numero
                    </th>
                    <td>
                        <input class="validate[required] text-input" formato="numero" runat="server" id="txtNU_ADQUISICION"
                            maxlength="5" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Volumen
                    </th>
                    <td>
                        <input runat="server" id="txtTX_VOLUMEN" maxlength="15" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Año
                    </th>
                    <td>
                        <input runat="server" id="txtTX_ANO" formato="numero" maxlength="4" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Periodo
                    </th>
                    <td>
                        <input runat="server" id="txtTX_PERIODO" maxlength="15" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Fecha Adquisición
                    </th>
                    <td>
                        <input runat="server" formato="fecha" id="txtFE_ADQUISICION" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Forma ingreso
                    </th>
                    <td>
                        <select runat="server" id="cboFORMA_INGRESO">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        Ubicación
                    </th>
                    <td>
                        <select runat="server" id="cboUBICACION">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        Observación
                    </th>
                    <td>
                        <textarea cols="0" rows="0" maxlength="500" runat="server" id="txtTX_OBSERVACION"></textarea>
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
                    <td style="text-align: center;" colspan="2">
                        <a href="#" onclick="pGrabaAdquisicion();" class="btnNormal"><span class="save">Grabar</span></a>&nbsp;<a href="#" onclick="pCancelar();"
                                class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input type="hidden" id="hdnID_ADQUISICION" runat="server" />
    <input type="hidden" id="hdnID_MATERIAL" runat="server" />
        <input type="hidden" id="hdnBANDERA" runat="server" />
    </form>
</body>
</html>
