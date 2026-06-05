<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_boletin_campos.aspx.vb"
    Inherits="Biblioteca.wf_boletin_campos" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Campos del Boletín</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />

    <script type="text/javascript">
        function p_Cancelar() {
            window.returnValue = '0X0';
            window.close();
        }
					
    </script>

</head>
<body>
    <form id="Fondo" method="post" runat="server">
    <div id="divTitulo100por">
        Campos&nbsp;del&nbsp;Boletin<br>
    </div>
    <div id="divContenido100por">
    <span id="pError" runat="server"></span>
        <table class="tbl">
            <tbody>
                <tr>
                    <th>
                        Material: Monografico
                    </th>
                    <!--<th>
							Material: Articulo</th>-->
                    <!--<th>
							Material: Publicación</th>-->
                    <th>
                        Analitico: Monografico
                    </th>
                    <th>
                        Analitico: Publicación Periodica
                    </th>
                </tr>
                <tr>
                    <td>
                        <asp:CheckBoxList CssClass="tbl" ID="chk_materi_mono" runat="server">
                            <asp:ListItem Value="Signatura">Signatura</asp:ListItem>
                            <asp:ListItem Value="Autor">Autor</asp:ListItem>
                            <asp:ListItem Value="Titulo">Titulo</asp:ListItem>
                            <asp:ListItem Value="Descripcionfisica">Descripci&#243;n fisica</asp:ListItem>
                            <asp:ListItem Value="PiedeImprenta">Pie de Imprenta</asp:ListItem>
                            <asp:ListItem Value="Serie">Serie</asp:ListItem>
                            <asp:ListItem Value="Edicion">Edici&#243;n</asp:ListItem>
                            <asp:ListItem Value="ISBN">ISBN</asp:ListItem>
                            <asp:ListItem Value="ISSN">ISSN</asp:ListItem>
                            <asp:ListItem Value="Notasgenerales">Notas generales</asp:ListItem>
                            <asp:ListItem Value="Resumen">Resumen</asp:ListItem>
                            <asp:ListItem Value="Descriptor">Descriptor</asp:ListItem>
                        </asp:CheckBoxList>
                    </td>
                    <!--<td><asp:checkboxlist CssClass="tbl" id="chk_materi_arti" runat="server">
								<asp:ListItem Value="Autor">Autor</asp:ListItem>
								<asp:ListItem Value="Titulo">Titulo</asp:ListItem>
								<asp:ListItem Value="Paginas">Paginas</asp:ListItem>
								<asp:ListItem Value="FechaPublicacion">Fecha Publicaci&#243;n</asp:ListItem>
								<asp:ListItem Value="Fuente">Fuente</asp:ListItem>
								<asp:ListItem Value="Resumen">Resumen</asp:ListItem>
								<asp:ListItem Value="Descriptor">Descriptor</asp:ListItem>
							</asp:checkboxlist></td>-->
                    <!--<td><asp:checkboxlist CssClass="tbl" id="chk_materi_publi" runat="server">
								<asp:ListItem Value="Titulo">Titulo</asp:ListItem>
								<asp:ListItem Value="Lugar">Lugar</asp:ListItem>
								<asp:ListItem Value="Editorial">Editorial</asp:ListItem>
								<asp:ListItem Value="Periodicidad">Periodicidad</asp:ListItem>
								<asp:ListItem Value="ISSN">ISSN</asp:ListItem>
								<asp:ListItem Value="Descriptor">Descriptor</asp:ListItem>
							</asp:checkboxlist></td>-->
                    <td>
                        <asp:CheckBoxList CssClass="tbl" ID="chk_materi_analit_mono" runat="server">
                            <asp:ListItem Value="Autor">Autor</asp:ListItem>
                            <asp:ListItem Value="Titulo">Titulo</asp:ListItem>
                            <asp:ListItem Value="Paginas">Paginas</asp:ListItem>
                            <asp:ListItem Value="Resumen">Resumen</asp:ListItem>
                            <asp:ListItem Value="Descriptores">Descriptores</asp:ListItem>
                            <asp:ListItem Value="TituloMonografico">Titulo Monográfico</asp:ListItem>
                            <asp:ListItem Value="AutorMonografico">Autor Monográfico</asp:ListItem>
                            <asp:ListItem Value="Signatura">Signatura</asp:ListItem>
                        </asp:CheckBoxList>
                    </td>
                    <td>
                        <asp:CheckBoxList CssClass="tbl" ID="chk_materi_analit_publi" runat="server">
                            <asp:ListItem Value="Autor">Autor</asp:ListItem>
                            <asp:ListItem Value="Titulo">Titulo</asp:ListItem>
                            <asp:ListItem Value="Paginas">Paginas</asp:ListItem>
                            <asp:ListItem Value="Resumen">Resumen</asp:ListItem>
                            <asp:ListItem Value="Descriptores">Descriptores</asp:ListItem>
                            <asp:ListItem Value="Adquisicion">Adquisición</asp:ListItem>
                            <asp:ListItem Value="TituloPublicacionPeriodica">Titulo Publicación Periodica</asp:ListItem>
                            <asp:ListItem Value="LugarPublicacionPeriodica">Lugar Publicación Periodica</asp:ListItem>
                            <asp:ListItem Value="PeriodicidadPublicacionPeriodica">Periodicidad Publicación Periodica</asp:ListItem>
                        </asp:CheckBoxList>
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="3">
                        <asp:Button CssClass="submit" Text="Grabar" ID="btn_grabar" runat="server"></asp:Button>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <div id="divBotones100por">
    </div>
    </form>
</body>
</html>
