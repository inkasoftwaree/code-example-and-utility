<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="default.aspx.vb" Inherits="Biblioteca.default_" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Sistema de biblioteca</title>
    <meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script type="text/javascript">
        function pEjecutarCopiaBD() {
            $("#hdnBANDERA").val('COPIASEGURIDAD');
            refresh();
        }
        function refresh() { $("#default").submit(); };

    </script>

</head>
<body>
    <form id="default" method="post" runat="server">
    <div id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" EnableViewState="False" runat="server"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
     <span id="pError" runat="server"></span>
        <table style="text-align: right; float:right; width:250px " class="tblform">
            <tr>
                <th style="width: 200px">
                    Realizar una Copia de Seguridad
                </th>
                <td>
                    <a href="#" onclick="pEjecutarCopiaBD();" title="Ejecutar" class="btnNormal"><span
                        title="Ejecutar" class="acepta">&nbsp;</span> </a>
                </td>
            </tr>
        </table>
    </div>
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
