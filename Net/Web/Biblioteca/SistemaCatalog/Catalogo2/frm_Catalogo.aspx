<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="frm_Catalogo.aspx.vb"
    Inherits="Catalogo2.frm_Catalogo" %>

<%@ Register Src="Controles/ucPager.ascx" TagName="ucPager" TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head2" runat="server">
    <title>Catalogo de Libros del JNE</title>
    <link href="Estilo/cssBase.css" type="text/css" rel="stylesheet" media="all" />
    <link href="Estilo/cssTablas.css" type="text/css" rel="stylesheet" media="all" />
    <link href="Estilo/cssPaginacion.css" type="text/css" rel="stylesheet" media="all" />
    <link href="JSCript/JQuery/css/jquery-ui.css" type="text/css" rel="stylesheet" media="all" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">




        function f_key_Acepta() {
            if (event.keyCode == 13 && document.getElementById('btnBuscar').disabled == false) {
                f_Buscar();
            }
        }

        function pBuscarMaterial(TX_OPCION_BUSCA, ID) {
            $("#hdnBANDERA").val(TX_OPCION_BUSCA);
            $("#hdnCODIGO").val(ID);
            refresh();
        }

        function pDetalleMaterial(obj, ID_MATERIAL, ID_ANALITICO, ID_TIPO_MATERIAL) {
            $("#success").load("frm_catalogo_mas_detalle.aspx?ID_TIPO_MATERIAL=" + ID_TIPO_MATERIAL + "&ID_MATERIAL=" + ID_MATERIAL + "&ID_ANALITICO=" + ID_ANALITICO, function(response, status, xhr) {
                if (status == "error") {
                } else {
                    $.fx.speeds._default = 200;
                    $("#dialog").dialog({
                        autoOpen: false,
                        hide: 'explode',
                        show: "show",
                        height: 500,
                        width: 600,
                        modal: true,
                        closeOnEscape: true,
                        title: 'Descripción'
                    });
                    $("#dialog").dialog("open");
                }
            });
            $(obj).bind('click', cancelEvent);
        }

        function pReservarMaterial(obj, ID_MATERIAL, ID_ANALITICO, ID_TIPO_MATERIAL, ID_ADQUISICION) {
            window.open("frm_catalogo_reservar_material.aspx?ID_TIPO_MATERIAL=" + ID_TIPO_MATERIAL + "&ID_MATERIAL=" + ID_MATERIAL + "&ID_ANALITICO=" + ID_ANALITICO + "&ID_ADQUISICION=" + ID_ADQUISICION, "CEDIE", "menubar=0,scrollbars=1,status=1,resizable=1,width=730,height=580");
            $(obj).bind('click', cancelEvent);
        }

        function refresh() { document.getElementById('frm_Catalogo').submit(); }
				
    </script>

</head>
<body>
    <form defaultfocus="txtBusca" id="frm_Catalogo" runat="server">
    <div id="dialog">
        <div id="success">
        </div>
    </div>
    <div id="EncabezadoPagina">
        <img alt="Logo" style="width: 800px" src="Imagenes/cabecera_catalogo.png" />
    </div>
    <div id="divTitulo800">
        Catalogo de Libros, Artículos y Publicaciones Periodicas <span id="pError" runat="server">
        </span>
    </div>
    <div id="divContenido800">
        <table class="tbl">
            <tbody>
                <!--
						<tr>
							<th>Ubicación</th>							
							<td><select class="select" runat="server" id="cbo_ubicacion">								
							</select> </td>
						</tr>
						-->
                <tr>
                    <th style="width: 150px">
                        Buscar por
                    </th>
                    <td>
                        <asp:RadioButtonList onclick="document.getElementById('txtBusca').focus();" CssClass="tbl"
                            BorderWidth="0" CellPadding="0" CellSpacing="0" BorderColor="#ffffff" BorderStyle="None"
                            ID="optBuscarLibro" runat="server" RepeatDirection="Horizontal">
                            <asp:ListItem Value="01">Autor</asp:ListItem>
                            <asp:ListItem Value="02" Selected="True">Titulo</asp:ListItem>
                            <asp:ListItem Value="03">Descriptores</asp:ListItem>
                            <asp:ListItem Value="04">Todos los campos</asp:ListItem>
                        </asp:RadioButtonList>
                    </td>
                </tr>
                <tr>
                    <th>
                        Palabra de búsqueda
                    </th>
                    <td>
                        <input type="text" id="txtBusca" maxlength="100" style="width: 100%" class="text"
                            onkeypress="f_key_Acepta();" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2" align="center">
                        <input type="button" class="submit" id="btnBuscar" onclick="pBuscarMaterial('BUSCANORMAL',0)"
                            value="Buscar" runat="server" />
                    </td>
                </tr>
            </tfoot>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" ID="rptMATERIAL">
                <ItemTemplate>
                    <tr>
                        <td>
                            <span>
                                <%# Container.ItemIndex +1 %></span>
                        </td>
                        <td>
                            <a runat="server" id="aPDF"  href="#" ><img alt="" style="width: 80px; height: 80px;" src="hdlCaratula.ashx?ID_MATERIAL=<%#Eval("ID_MATERIAL")%>" /></a>
                        </td>
                        <td>
                            <span>
                                <%#Eval("TX_TIPO_MATERIAL")%>
                            </span><a href="#" onclick="pDetalleMaterial(this,<%#Eval("ID_MATERIAL")%>,<%#Eval("ID_ANALITICO")%>,<%#Eval("ID_TIPO_MATERIAL")%>);">
                                Visualizar en detalle&nbsp;&raquo;</a>&nbsp;/&nbsp;<a href="#" onclick="pReservarMaterial(this,'<%#Eval("ID_MATERIAL")%>','<%#Eval("ID_ANALITICO")%>','<%#Eval("ID_TIPO_MATERIAL")%>','<%#Eval("ID_ADQUISICION")%>');">Reservar&nbsp;&raquo;</a><br />
                            <font color="#336699">Autor:&nbsp;</font><%#Eval("tx_autor_material")%><br />
                            <font color="#336699">Titulo:&nbsp;</font><%#Eval("tx_titulo_material")%><br />
                            <font color="#336699">Descriptor:&nbsp;</font><%#Eval("tx_descriptor")%><br />
                            <font color="#336699">Signatura:&nbsp;</font><%#Eval("TX_SIGNATURA_MATERIAL")%>
                        </td>
                    </tr>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        <uc1:ucPager ID="ucPager1" runat="server" />
    </div>
    <div id="divTitulo800">
        Biblioteca del Jurado Nacional de Elecciones
    </div>
    <input id="hdnBANDERA" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    </form>
</body>
</html>
