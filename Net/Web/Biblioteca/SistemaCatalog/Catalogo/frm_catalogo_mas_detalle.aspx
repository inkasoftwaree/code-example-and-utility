<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="frm_catalogo_mas_detalle.aspx.vb"
    Inherits="Catalogo.frm_catalogo_mas_detalle" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Detalle</title>   
    <link  href="Estilo/cssBase.css" type="text/css" rel="stylesheet" media="all" />
    <link href="Estilo/cssTablas.css"  type="text/css" rel="stylesheet" media="all" />
    <link href="Estilo/cssPaginacion.css" type="text/css" rel="stylesheet" media="all" />
</head>
<body >
    <form id="frm_catalogo_mas_detalle" method="post" runat="server">
    <img src="Imagenes/cabecera_catalogo.png" alt="" /><br />
    <table runat="server" id="tbl_preliminar" border="0">
        <tr>
            <td runat="server" id="td_caratula">
                <div style="width: 180px; height: 180px">
                    <asp:Image runat="server" ID="imgCARATULA" />
                </div>
            </td>
            <td>
                <div runat="server" id="div_material">
                </div>
            </td>
        </tr>
    </table>
    </form>
</body>
</html>
