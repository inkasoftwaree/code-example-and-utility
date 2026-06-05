<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_CargarArchivo.aspx.vb"
    Inherits="Biblioteca.wf_CargarArchivo" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Grabar Archivo</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JScript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        $(function() {

        });

        function pAgregarArchivo() {
            document.getElementById('hdnBANDERA').value = "GRABAARCHIVO";
            document.getElementById('wf_CargarArchivo').submit();
        }
       
    </script>

</head>
<body>
    <form id="wf_CargarArchivo" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Agregar Archivo</caption>
            <tbody>
                <tr>
                    <th>
                        Tipo Archivo
                    </th>
                    <td>
                        <select runat="server" id="cboTIPO_ARCHIVO">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        Archivo
                    </th>
                    <td>
                        <input type="file" title="Seleccionar Archivo" accesskey="image/jpg, Adobe/pdf" id="filCARGA"
                            runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2">
                        <a href="#" onclick="pAgregarArchivo();" class="btnNormal"><span class="edit">Grabar</span></a>
                        &nbsp;<a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
