<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_no_autorizado.aspx.vb"
    Inherits="Biblioteca.wf_no_autorizado" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Acceso Denegado</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
</head>
<body>
    <form id="Form1" method="post" runat="server">
    <table id="Table1" class="tbl" cellspacing="0" cellpadding="0" width="100%" border="0">
        <thead>
            <tr>
                <th colspan="2">
                    CONTROL DE ACCESO
                </th>
            </tr>
        </thead>
        <tbody>
            <tr>
                <td width="13%" rowspan="4" align="center" valign="middle">
                    <img style="width: 32px; height: 32px" height="40" alt="" src="images/SinAcceso.gif"
                        width="38" />
                </td>
                <td width="87%" style="height: 7px">
                    &nbsp;
                </td>
            </tr>
            <tr>
                <td>
                    Ud no tiene permiso para ingresar a la opción:
                </td>
            </tr>
            <tr>
                <td>
                    &nbsp;<asp:Label ID="lblOpcion" runat="server"></asp:Label>
                </td>
            </tr>
            <tr>
                <td>
                </td>
            </tr>
            <tr>
                <th colspan="2">
                </th>
            </tr>
        </tbody>
    </table>
    </form>
</body>
</html>
