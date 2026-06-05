<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_NuevoMaterial.aspx.vb"
    Inherits="Biblioteca.wf_NuevoMaterial" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Nuevo Material</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />

    <script type="text/javascript">

        function pNuevo(ID_TIPO_MATERIAL) {
            var largo = 750;
            var altura = 600;
            var top = (screen.height - altura) / 2;
            var izquierda = (screen.width - largo) / 2;
            var propiedades = "top=" + top + ",left=" + izquierda + ",toolbar=no,location=no, menubar=no,scrollbars,status, resizable=yes,width=" + largo + ",height=" + altura;
            //1=Monografico,2=Articulo,3=Publicacion Periodica
            if (ID_TIPO_MATERIAL == '1') { nuevaVentana = window.open("wf_monografico.aspx?estadoPag=1&ID_MATERIAL=0", "CEDIE", propiedades); }
            if (ID_TIPO_MATERIAL == '2') { nuevaVentana = window.open("frm_Articulo.aspx?estadoPag=1&ID_MATERIAL=0", "CEDIE", propiedades); }
            if (ID_TIPO_MATERIAL == '3') { nuevaVentana = window.open("wf_publicacion.aspx?estadoPag=1&ID_MATERIAL=0", "CEDIE", propiedades); }
            nuevaVentana.focus();
        }
			
    </script>

</head>
<body>
    <form id="wf_NuevoMaterial" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" runat="server" EnableViewState="False"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <table summary="Busqueda" class="tblbusca">
            <caption>
               Gestionar Libro
            </caption>
            <tr>
                <td style="text-align:center">
                    <a style="float:none" class="btnNormal" href="#" onclick="pNuevo('1');">
                        <img style="width:90px; height:90px" alt="Libro" src="images/Libro.png" /><br />Nuevo Libro</a>
                </td>
                <td style="text-align:center; visibility: hidden">
                    <a href="#" onclick="pNuevo('2');">
                        <img alt="Articulo" src="images/Articulo.png" /><br />Artículo</a>
                </td>
                <td style="text-align:center; visibility: hidden">
                    <a  style="float:none" class="btnNormal" href="#" onclick="pNuevo('3');">
                        <img style="width:90px; height:90px" alt="Publicaciones" src="images/publicaciones.png" /><br />Publicaciones
                        Periodicas</a>
                </td>
            </tr>
        </table>
    </div>
    </form>
</body>
</html>
