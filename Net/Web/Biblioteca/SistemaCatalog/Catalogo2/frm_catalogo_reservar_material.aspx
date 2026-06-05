<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="frm_catalogo_reservar_material.aspx.vb"
    Inherits="Catalogo2.frm_catalogo_reservar_material" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Material Seleccionado</title>
    <link href="Estilo/cssBase.css" type="text/css" rel="stylesheet" media="all" />
    <link href="Estilo/cssPaginacion.css" type="text/css" rel="stylesheet" media="all" />
    <link href="Estilo/cssTablas.css" type="text/css" rel="stylesheet" media="all" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script type="text/javascript">


        function p_Selecciona(id_adquisicion) {
            opener.document.getElementById('hdn_bandera').value = 'SELECCIONLIBRO';
            opener.document.getElementById('hdn_codigo').value = id_adquisicion;
            //opener.document.all.hdn_bandera.value='SELECCIONLIBRO';
            //opener.document.all.hdn_codigo.value=id_adquisicion;
            opener.refresh();
            window.close();
        }

        function p_Busca() {
            document.getElementById('btn_busca').disabled = true;
            document.getElementById('hdn_bandera').value = "BUSCA";
            refresh();
        }



        function refresh() { document.getElementById('frm_catalogo_reservar_material').submit(); }
    </script>

</head>
<body>
    <form id="frm_catalogo_reservar_material" method="post" runat="server">
    <img src="Imagenes/cabecera_catalogo.png" alt="Logo" /><br />
    <div id="divTitulo100por">
        Material Seleccionado
    </div>
    <div runat="server" id="div_material">
    </div>
    <div runat="server" id="divTitulo100por">Cantidad Disponible</div>
    <table class="tbl">
        <asp:Repeater runat="server" ID="rpt_adqusiciones">
            <HeaderTemplate>
                <tr>
                    <th>
                        Ubicación del Material
                    </th>
                    <th>
                        Cantidad disponible
                    </th>
                    <th>
                    </th>
                </tr>
            </HeaderTemplate>
            <ItemTemplate>
                <tr>
                    <td>
                        <%#Eval("TX_UBICACION")%>
                    </td>
                    <td>
                        <%#Eval("QT_ADQUISICIONES")%>
                    </td>
                    <td>
                        <asp:LinkButton runat="server" CommandArgument='<%#Eval("ID_UBICACION")%>' CommandName="RESERVAR"
                            ID="lnk_reservar" CssClass="btnGrilla">Reservar</asp:LinkButton>
                    </td>
                </tr>
            </ItemTemplate>
        </asp:Repeater>
    </table>
    <div id="divTitulo100por">
        Biblioteca del Jurado Nacional de Elecciones</div>
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnID_ANALITICO" type="hidden" runat="server" />
    <input id="hdnID_TIPO_MATERIAL" type="hidden" runat="server" />
    <input id="hdnID_ADQUISICION" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
