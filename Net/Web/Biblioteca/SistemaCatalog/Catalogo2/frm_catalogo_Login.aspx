<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="frm_catalogo_Login.aspx.vb"
    Inherits="Catalogo2.frm_catalogo_Login" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Login</title>
    <link href="Estilo/cssBase.css" type="text/css" rel="stylesheet" media="all" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script type="text/javascript" language="javascript">



        function f_key_Acepta() {
            if (event.keyCode == 13 && document.getElementById('btn_ingresa').disabled == false) {
                p_Acepta();
            }
        }

        function p_Acepta() {
            document.getElementById('btn_ingresa').disabled = true;
            document.getElementById('hdn_bandera').value = "ACEPTA";
            refresh();
        }

        function p_Cerrar() {
            window.close();
        }

        function refresh() { document.getElementById('frm_catalogo_Login').submit(); }			
    </script>

</head>
<body>
    <form defaultfocus="txt_usuario" id="frm_catalogo_Login" method="post" runat="server">
    <div id="EncabezadoPagina" runat="server">
        <img src="Imagenes/cabecera_catalogo.png">
    </div>
    <div id="divTitulo100por">
        Ingrese Usuario y clave de red
    </div>
    <div runat="server" id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tbl">
            <tbody>
                <tr>
                    <th>
                        Usuario:
                    </th>
                    <td>
                        <input class="text" id="txt_usuario" maxlength="30" style="width: 100px" tabindex="1"
                            type="text" runat="server">
                    </td>
                </tr>
                <tr>
                    <th>
                        Clave:
                    </th>
                    <td>
                        <input class="text" onkeypress="f_key_Acepta();" maxlength="30" id="txt_clave" style="width: 100px"
                            tabindex="2" type="password" runat="server">
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2">
                        <input class="submit" id="btn_ingresa" onclick="p_Acepta();" type="button" value="Finalizar reserva"
                            runat="server">
                        <input class="submit" id="btn_cancela" onclick="p_Cerrar();" type="button" value="Cancelar"
                            runat="server">
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <div id="divTitulo100por" runat="server">
        Biblioteca del Jurado Nacional de Elecciones</div>
    <input id="hdn_codigo" type="hidden" runat="server" />
    <input id="hdn_id_material" type="hidden" runat="server" />
    <input id="hdn_id_analitico" type="hidden" runat="server" />
    <input id="hdn_id_tipo_material" type="hidden" runat="server" />
    <input id="hdn_id_adquisicion" type="hidden" runat="server" />
    <input id="hdn_id_ubicacion" type="hidden" runat="server" />
    <input id="hdn_bandera" type="hidden" runat="server" />
    </form>
</body>
</html>
