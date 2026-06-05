<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_Login.aspx.vb" Inherits="Biblioteca.wf_Login" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Autentificación</title>
    <link href="css/css_all.css" type="text/css" rel="Stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        function pkeyAcepta(e) {
            var evento = e || window.event;
            if (evento.keyCode == 13 && $("#btnIngresa").attr("disabled") == undefined) {
                    pAcepta();
            }
        }


        function pAcepta() {
            $("#btnIngresa").attr("disabled", true);
            $("#hdn_bandera").val('ACEPTA');
            $("#wf_Login").submit();
        }

    </script>

</head>
<body>
    <form defaultfocus="txt_usuario" id="wf_Login" method="post"
    runat="server">
    <div style="background-color: #6994b6; padding:0px; width:800px; text-align: center; border: 0px; margin: 0 auto;">
        <span id="pError" runat="server"></span>
        <img src="Images\login_superior.jpg" alt="" />
        <table style="background-color: #6994b6; padding: 0px; text-align: center; border: 0px; margin: 0 auto;">
            <tr>
                <td style="color: White; width: 50%;">
                    Usuario
                </td>
                <td style="width: 50%">
                    <input style="float: none; width: 100px;" id="txt_usuario" value="jabregu" tabindex="1" type="text" maxlength="30" runat="server" />
                </td>
            </tr>
            <tr>
                <td colspan="2" style="height: 20px;">
                </td>
            </tr>
            <tr>
                <td style="color: White;">
                    Clave
                </td>
                <td style="width: 50%">
                    <input onkeydown="pkeyAcepta(event);" id="txt_clave" style="width: 100px" value="" tabindex="2"
                        type="password" maxlength="20" runat="server" />
                </td>
            </tr>
            <tr>
                <td colspan="2" style="height: 20px;">
                </td>
            </tr>
            <tr>
                <td colspan="2" style="text-align: center;">
                    <input class="submit" id="btnIngresa" onclick="pAcepta();" type="button" value="Ingresar"
                        runat="server" />
                </td>
            </tr>
            <tr>
                <td colspan="2" style="height: 100px;">
                </td>
            </tr>
        </table>
        <img src="Images\login_inferior.jpg" alt="" />
    </div>
    <input id="hdn_bandera" type="hidden" runat="server" />
    </form>
</body>
</html>
