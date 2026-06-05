<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="frm_catalogo_reservar_material.aspx.vb"
    Inherits="Catalogo.frm_catalogo_reservar_material" %>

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
    <div id="divTitulo100por">
        Cantidad Disponible</div>
    <p runat="server" id="p_Mensaje">
        En este momento el material no se encuentra disponible para reservar.</p>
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
                        <%#Eval("tx_ubicacion")%>
                    </td>
                    <td>
                        <%#Eval("qt_adquisiciones")%>
                    </td>
                    <td>
                        <asp:LinkButton runat="server" CommandArgument='<%#Eval("id_ubicacion")%>'
                            CommandName="RESERVAR" ID="lnk_reservar" CssClass="lnk_button">Reservar</asp:LinkButton>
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
