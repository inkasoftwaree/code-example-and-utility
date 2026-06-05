<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_cliente.aspx.vb" Inherits="Biblioteca.wf_cliente" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mantenimiento Clientes</title>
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
            $("#wf_cliente").validationEngine({ promptPosition: "topLeft", scroll: false });

        });

        function pGrabarCliente() {
            if ($("#wf_cliente").validationEngine('validate') == true) {
                $("#hdnBANDERA").val('GRABA');
                refresh();
            }
        }


        function refresh() {
            $("#wf_cliente").submit();
        }
        
    </script>

</head>
<body>
    <form id="wf_cliente" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class='tblform'>
            <caption>
                Mantenimiento Clientes</caption>
            <tbody>
                <tr>
                    <th style="width: 130px;">
                        Codigo
                    </th>
                    <td>
                        <label runat="server" id="lblID_CLIENTE">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        DNI
                    </th>
                    <td>
                        <input id="txtTX_IDENTIDAD" type="text" formato="numero" runat="server" maxlength="8" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Nombre<sup>*</sup>
                    </th>
                    <td>
                        <input id="txtTX_NOMBRE" type="text" runat="server" maxlength="35" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Apellido Paterno
                    </th>
                    <td>
                        <input id="txtTX_APELLIDO_P" type="text" runat="server" maxlength="40" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Apellido Materno
                    </th>
                    <td>
                        <input id="txtTX_APELLIDO_M" type="text" runat="server" maxlength="40" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Fecha de Nacimiento
                    </th>
                    <td>
                        <input id="txtFE_NACIMIENTO" formato="fecha" type="text" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Correo electronico
                    </th>
                    <td>
                        <input id="txtTX_EMAIL" type="text" runat="server" maxlength="50" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Teléfono personal
                    </th>
                    <td>
                        <input id="txtTX_TELEFONO_PERSONAL" type="text" runat="server" maxlength="15" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Teléfono Celular
                    </th>
                    <td>
                        <input id="txtTX_MOVIL_PERSONAL" type="text" runat="server" maxlength="15" />
                    </td>
                </tr>
                <tr>
                    <th>
                        Dirección
                    </th>
                    <td>
                        <textarea cols="0" rows="0" maxlength="100" runat="server" id="txtTX_DIRECCION"></textarea>
                    </td>
                </tr>             
            </tbody>
            <tfoot>
                <tr>
                    <td style="text-align: center;" colspan="2">
                        <a href="#" onclick="pGrabarCliente();" class="btnNormal"><span class="save">Grabar</span></a>
                        <a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input type="hidden" id="hdnID_CLIENTE" runat="server" />
    <input type="hidden" id="hdnBANDERA" runat="server" />
    </form>
</body>
</html>
