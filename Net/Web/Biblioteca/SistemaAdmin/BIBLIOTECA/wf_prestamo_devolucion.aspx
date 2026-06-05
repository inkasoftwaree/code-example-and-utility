<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_prestamo_devolucion.aspx.vb"
    Inherits="Biblioteca.wf_prestamo_devolucion" %>

<%@ Register Src="Controles/ucEtiquetaMaterial.ascx" TagName="ucEtiquetaMaterial"
    TagPrefix="uc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Devolver Prestamo</title>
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
            $("#wf_prestamo_devolucion").validationEngine({ promptPosition: "topLeft", scroll: false });
            $("#chkRENOVAR").bind("click", function() {
                if ($("#chkRENOVAR").is(":checked")) {
                    $("#trRENOVAR").css("display", "block");
                    $("#spaMENSAJE").css("display", "inline");
                    pAgregarDias();
                } else {
                    $("#trRENOVAR").css("display", "none");
                    $("#spaMENSAJE").css("display", "none");
                }
            });
        });


        function pAgregarDias() {
            $("#txtFE_DEVOLUCION").val(fSumarFecha(3, 5, $("#txtFE_DEVOLUCION_EFECTIVA").val(), "00:00:00", 1));
        }


        function pDevolverPrestamo(obj) {
            if ($("#wf_prestamo_devolucion").validationEngine('validate') == true) {
                $("#hdnBANDERA").val('DEVOLVERPRESTAMO');
                refresh();
            }
        }

        function refresh() { $("#wf_prestamo_devolucion").submit(); };
    </script>

</head>
<body>
    <form id="wf_prestamo_devolucion" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Devolver Prestamo</caption>
            <tbody>
                <tr>
                    <td colspan="2">
                        <uc1:ucEtiquetaMaterial ID="ucEtiquetaMaterial1" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th style="width: 170px">
                        Cliente
                    </th>
                    <td>
                        <label runat="server" id="lblCLIENTE">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Fecha Reserva
                    </th>
                    <td>
                        <label runat="server" id="lblFE_RESERVA">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Fecha Prestamo
                    </th>
                    <td>
                        <label runat="server" id="lblFE_PRESTAMO">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Fecha de Devolucion
                    </th>
                    <td>
                        <label runat="server" id="lblFE_DEVOLUCION">
                        </label>
                    </td>
                </tr>
                <tr>
                    <th>
                        Fecha de Devolucion Efectiva<span style="display: none;" id="spaMENSAJE"> y Fecha de
                            Prestamo</span>
                    </th>
                    <td>
                        <input class="validate[required] text-input" id="txtFE_DEVOLUCION_EFECTIVA" formato="fecha"
                           type="text" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th colspan="2">
                        Renovar de Prestamo<input type="checkbox" id="chkRENOVAR" runat="server" />
                    </th>
                </tr>
                <tr style="display: none;" id="trRENOVAR">
                    <th>
                        Fecha de Devolución
                    </th>
                    <td>
                        <input class="validate[required] text-input" id="txtFE_DEVOLUCION" formato="fecha"
                           type="text" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="2">
                    <a href="#" onclick="pDevolverPrestamo(this);" class="btnNormal"><span class="acepta">Aceptar</span></a><a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
        <input id="hdnID_PRESTAMO" type="hidden" runat="server" />
        <input id="hdnID_MATERIAL" type="hidden" runat="server" />
        <input id="hdnID_ADQUISICION" type="hidden" runat="server" />
        <input id="hdnCODIGO" type="hidden" runat="server" />
        <input id="hdnBANDERA" type="hidden" runat="server" />
    </div>
    </form>
</body>
</html>
