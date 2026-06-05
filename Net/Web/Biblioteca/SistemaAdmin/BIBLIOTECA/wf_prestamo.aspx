<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_prestamo.aspx.vb" Inherits="Biblioteca.wf_prestamo" %>

<%@ Register Src="Controles/ucBuscarMaterial.ascx" TagName="ucBuscarMaterial" TagPrefix="uc1" %>
<%@ Register Src="Controles/ucEtiquetaMaterial.ascx" TagName="ucEtiquetaMaterial"
    TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mantenimiento de Prestamos</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery-ui.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui_core.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_widget.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_position.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_autocomplete.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_maskedinput.js" type="text/javascript"></script>

      <link href="JSCript/JQuery/css/ui_datepicker.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/ui_datepicker.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/ui_datepicker-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        $(function() {
            $("#wf_prestamo").validationEngine({ promptPosition: "topLeft", scroll: false });
            pAutocomplete($("#txtTX_CLIENTE"), $("#ulCLIENTE"), "ConsultasJSON.aspx", "CLIENTE", 1);
        });

        function pGrabaPrestamo(obj) {
            if ($("#wf_prestamo").validationEngine('validate') == true) {
                $("#hdnCLIENTE").val(pGetItems($("#ulCLIENTE")));
                if ($("#hdnCLIENTE").val() == '') {
                    alert("Ingrese Cliente"); return;
                }
                $("#hdnBANDERA").val('GRABA');
                refresh();
            }
        }

        function refresh() { $("#wf_prestamo").submit(); };
    </script>

</head>
<body>
    <form id="wf_prestamo" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption runat="server" id="capTITULO">
                Mantenimiento de Prestamo</caption>
            <tbody>
                <tr>
                    <th style="width: 130px;">
                        <uc1:ucBuscarMaterial ID="ucBuscarMaterial1" runat="server" />
                        Material(es)
                    </th>
                    <td>
                        <table class="tblGrilla">
                            <asp:Repeater runat="server" ID="rptMATERIAL">
                                <ItemTemplate>
                                    <tr>
                                        <td rowspan="2">
                                           
                                                <%# Container.ItemIndex + 1 %>.-
                                            <input type="hidden" id="hdnID_ADQUISICION" runat="server" value='<%# Eval("ID_ADQUISICION")%>' />
                                        </td>
                                        <td colspan="2">
                                            <uc2:ucEtiquetaMaterial ID_MATERIAL_X_ADQUISICION='<%# Eval("ID_ADQUISICION")%>'
                                                ID="ucEtiquetaMaterial1" runat="server" />
                                        </td>
                                    </tr>
                                    <tr>
                                        <th>
                                            Fecha de Devolucion
                                        </th>
                                        <td>
                                            <input class="validate[required] text-input" value='<%# UTILITARIO.Funciones.Fecha(Eval("FE_DEVOLUCION")) %>'
                                                formato="fecha" id="txtFE_DEVOLUCION" runat="server" />
                                        </td>
                                    </tr>
                                </ItemTemplate>
                                <SeparatorTemplate>
                                    <tr>
                                        <td colspan="3">
                                            <hr />
                                        </td>
                                    </tr>
                                </SeparatorTemplate>
                            </asp:Repeater>
                        </table>
                    </td>
                </tr>
                <tr>
                    <th>
                      <a href="#" onclick="pAgregarCliente(this,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a>Cliente
                    </th>
                    <td>
                        <ul runat="server" id="ulCLIENTE" class="tagit">
                        </ul>
                        <input id="hdnCLIENTE" type="hidden" runat="server" />
                        <input runat="server" id="txtTX_CLIENTE" formato="autocompleta" maxlength="100" />
                    </td>
                </tr>              
                <tr>
                    <th>
                        Fecha Prestamo
                    </th>
                    <td>
                        <input class="validate[required] text-input"  formato="fecha"  id="txtFE_PRESTAMO" 
                            type="text" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td style="text-align: center;" colspan="2">
                    <a href="#" onclick="pGrabaPrestamo(this);" class="btnNormal"><span class="save">Grabar</span></a><a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnID_PRESTAMO" type="hidden" runat="server" />
    <input id="hdnID_TIPO_PRESTAMO" type="hidden" runat="server" />
    <input id="hdnMATERIALES_JSON" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
