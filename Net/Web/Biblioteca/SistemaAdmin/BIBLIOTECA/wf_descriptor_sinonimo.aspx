<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_descriptor_sinonimo.aspx.vb"
    Inherits="Biblioteca.wf_descriptor_sinonimo" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Sinonimos antiguos</title>
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" />
    <link href="css/css_all.css" type="text/css" rel="stylesheet" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_maskedinput.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">
       
		
					
    </script>

</head>
<body>
    <form id="Fondo" method="post" runat="server">
    <span id="pError" runat="server"></span>
    <asp:DataGrid CssClass="tbl" Width="100%" ShowFooter="true" ShowHeader="False" ID="dgr_descriptor_antiguo"
        runat="server" DataKeyField="id_descriptor_antiguo" AutoGenerateColumns="False">
        <FooterStyle CssClass="GridFooter"></FooterStyle>
        <AlternatingItemStyle CssClass="GridAltItem"></AlternatingItemStyle>
        <HeaderStyle CssClass="GridHeader"></HeaderStyle>
        <ItemStyle CssClass="GridItem"></ItemStyle>
        <Columns>
            <asp:TemplateColumn ItemStyle-Width="70%">
                <ItemTemplate>
                    <%# Container.DataItem("tx_descriptor_antiguo")%>
                </ItemTemplate>
                <EditItemTemplate>
                    <input class="text" maxlength="100" style="width: 90%" value='<%# Container.DataItem("tx_descriptor_antiguo")%>'
                        runat="server" id="txt_descriptor_antiguo_e" type="text" />
                </EditItemTemplate>
                <FooterTemplate>
                    <input class="text" maxlength="100" style="width: 90%" runat="server" id="txt_descriptor_antiguo_n"
                        type="text" />
                </FooterTemplate>
            </asp:TemplateColumn>
            <asp:TemplateColumn ItemStyle-Width="150px">
                <ItemStyle HorizontalAlign="Center"></ItemStyle>
                <FooterStyle HorizontalAlign="Center"></FooterStyle>
                <HeaderStyle HorizontalAlign="Center"></HeaderStyle>
                <EditItemTemplate>
                    <asp:LinkButton CssClass="lnk_button" CommandName="Update" runat="server" ID="lnkUpdate">
								<%# lst_lnk("LNKUPDATE") %>
                    </asp:LinkButton>
                    <asp:LinkButton CssClass="lnk_button" CommandName="Cancel" runat="server" ID="lnkCancel">
								<%# lst_lnk("LNKCANCEL") %>
                    </asp:LinkButton>
                </EditItemTemplate>
                <ItemTemplate>
                    <asp:LinkButton CssClass="lnk_button" CommandName="Edit" runat="server" ID="lnkEdit">
								<%# lst_lnk("LNKEDIT") %>
                    </asp:LinkButton>&nbsp;&nbsp; <a href="#" class="lnk_button" onclick="f_Del('<%# Container.DataItem("id_descriptor")%>');">
                        Eliminar</a>
                </ItemTemplate>
                <FooterTemplate>
                    <asp:LinkButton CssClass="lnk_button" CommandName="Add" runat="server" ID="lnkAdd">
								<%# lst_lnk("LNKUPDATE") %>
                    </asp:LinkButton>
                </FooterTemplate>
            </asp:TemplateColumn>
        </Columns>
    </asp:DataGrid>
    <input type="hidden" id="hdn_id_descriptor" value="0" runat="server">
    </form>
</body>
</html>
