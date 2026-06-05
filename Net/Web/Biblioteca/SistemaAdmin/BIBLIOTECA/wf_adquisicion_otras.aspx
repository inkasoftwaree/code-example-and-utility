<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_adquisicion_otras.aspx.vb"
    Inherits="Biblioteca.wf_adquisicion_otras" %>

<%@ Register Src="Controles/ucEtiquetaMaterial.ascx" TagName="ucEtiquetaMaterial"
    TagPrefix="uc1" %>
<%@ Register Src="Controles/Pager.ascx" TagName="Pager" TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Otras Adquisiciones</title>
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">
		
    </script>

</head>
<body>
    <form id="wf_adquisicion_otras" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Otras Aquisiciones</caption>
            <tr>
                <td>
                    <uc1:ucEtiquetaMaterial ID="ucEtiquetaMaterial1" runat="server" />
                </td>
            </tr>
        </table>
        <table class="tblGrilla">
            <asp:Repeater ID="rptADQUISICION_PUBLICACION" EnableViewState="false" runat="server">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Nro
                            </th>
                            <th>
                                Volumen
                            </th>
                            <th>
                                Año
                            </th>
                            <th>
                                Fecha
                            </th>
                            <th>
                                Periodo
                            </th>
                            <th>
                                Forma Ing.
                            </th>
                            <th>
                                Ubicación
                            </th>
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tr>
                        <td class="id" >
                                <%#Eval("ID_ADQUISICION")%>
                        </td>
                        <td style="width: 48px">
                            <%#Eval("NU_ADQUISICION")%>
                        </td>
                        <td>
                            <%#Eval("TX_VOLUMEN")%>
                        </td>
                        <td>
                            <%#Eval("TX_ANO")%>
                        </td>
                        <td>
                            <%#UTILITARIO.Funciones.Fecha(Eval("FE_ADQUISICION"))%>
                        </td>
                        <td>
                            <%#Eval("TX_PERIODO")%>
                        </td>
                        <td>
                            <%#Eval("TX_FORMA_INGRESO")%>
                        </td>
                        <td>
                            <%#Eval("TX_UBICACION")%>
                        </td>
                    </tr>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        <table class="tblGrilla">
            <asp:Repeater runat="server" EnableViewState="false" ID="rptADQUISICION_MONOGRAFICO">
                <HeaderTemplate>
                    <thead>
                        <tr>
                            <th>
                                ID
                            </th>
                            <th>
                                Número
                            </th>
                            <th>
                                Fecha
                            </th>
                            <th>
                                Forma
                            </th>
                            <th>
                                Ubicación
                            </th>
                        </tr>
                    </thead>
                </HeaderTemplate>
                <ItemTemplate>
                    <tbody>
                        <tr>
                            <td class="id" >
                                    <%#Eval("ID_ADQUISICION")%>
                            </td>
                            <td>
                                <%#Eval("NU_ADQUISICION")%>(OLD:<%#Eval("NU_ADQUISICION_OLD")%>)
                            </td>
                            <td>
                                <%# UTILITARIO.Funciones.Fecha(Eval("FE_ADQUISICION"))%>
                            </td>
                            <td>
                                <%#Eval("TX_FORMA_INGRESO")%>
                            </td>
                            <td>
                                <%#Eval("TX_UBICACION")%>
                            </td>
                        </tr>
                    </tbody>
                </ItemTemplate>
            </asp:Repeater>
        </table>
        <uc2:Pager ID="Pager1" runat="server" />
       <a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
    </div>
    <input type="hidden" id="hdnID_MATERIAL" runat="server" />
    <input type="hidden" id="hdnID_TIPO_MATERIAL" runat="server" />
    </form>
</body>
</html>
