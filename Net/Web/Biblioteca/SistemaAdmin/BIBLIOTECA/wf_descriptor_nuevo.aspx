<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_descriptor_nuevo.aspx.vb"
    Inherits="Biblioteca.wf_descriptor_nuevo" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head  id="Head1" runat="server">
    <title>Mantenimiento de Descriptores</title>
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
            $("#wf_descriptor_nuevo").validationEngine({ promptPosition: "topLeft", scroll: false });
        });

        function pGrabaDescriptor() {
            if ($("#wf_descriptor_nuevo").validationEngine('validate') == true) {
                $("#hdnBANDERA").val('GRABA');
                $("#wf_descriptor_nuevo").submit();
            }
        }
       
    </script>

</head>
<body  >
    <form defaultfocus="txtTX_DESCRIPTOR" id="wf_descriptor_nuevo" method="post" runat="server">
    <div id="divContenido100por">
    <span formato="wf_descriptor_busqueda" id="pError" runat="server"></span>
        <table class="tblform">
            <caption>Mantenimiento Descriptores</caption>
            <tbody>
                <tr>
                    <th style="width: 120px;" >
                        Nombre Descriptor
                    </th>
                    <td>
                        <input class="validate[required] text-input" id="txtTX_DESCRIPTOR" type="text" maxlength="100"
                            runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td style="text-align: center;" colspan="2">
                    <a href="#" onclick="pGrabaDescriptor();" class="btnNormal"><span class="save">Grabar</span></a><a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnID_DESCRIPTOR" type="hidden" runat="server" />  
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
