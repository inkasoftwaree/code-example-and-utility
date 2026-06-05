<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_seguimiento_busca_libro.aspx.vb"
    Inherits="Biblioteca.wf_seguimiento_busca_libro" %>

<%@ Register Src="Controles/ucBuscarMaterial.ascx" TagName="ucBuscarMaterial" TagPrefix="uc1" %>
<%@ Register Src="Controles/ucEtiquetaMaterial.ascx" TagName="ucEtiquetaMaterial"
    TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Buscar Libro</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/cssTab.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery-ui.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui_core.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_widget.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_position.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

        $(function() {
            $("#wf_seguimiento_busca_libro").validationEngine({ promptPosition: "topLeft", scroll: false });

        });

        function pGrabaSeguimientoDetalle() {
            if ($("#wf_seguimiento_busca_libro").validationEngine('validate') == true) {
                $("#hdnBANDERA").val('GRABA');
                refresh();
            }
        }

        function refresh() { $("#wf_seguimiento_busca_libro").submit(); };
    </script>

</head>
<body>
    <form id="wf_seguimiento_busca_libro" method="post" runat="server">
    <ul id="tabmenu">
        <li><a runat="server" id="liMATERIAL_MONOGRAFICO" href="#" onclick="pAgregarMaterialSeguimiento(this,$('#hdnID_SEGUIMIENTO').val(),0,0,1,1,1);">
            Material Monografico</a></li>
        <li><a runat="server" id="liPUBLICACION_PERIODICA" href="#" onclick="pAgregarMaterialSeguimiento(this,$('#hdnID_SEGUIMIENTO').val(),0,0,3,1,1);">
            Publicación Periodica</a></li>
        <li><a class="active" href="#">Buscar Existente</a></li>
    </ul>
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Buscar Material ó Publicacion Existente</caption>
            <tbody>
                <tr>
                    <th style="width: 170px;">
                        <uc1:ucBuscarMaterial ID="ucBuscarMaterial1" runat="server" />
                        Buscar Material
                    </th>
                    <td>
                        <uc2:ucEtiquetaMaterial ID="ucEtiquetaMaterial1" runat="server" />
                    </td>
                </tr>
                <tr runat="server" id="trCANTIDAD_ORDENADA">
                    <th>
                        Cantidad Ordenada
                    </th>
                    <td>
                        <input class="validate[required] text-input" maxlength="5" id="txtNU_CANTIDAD_ORDENADA"
                            formato="numero" type="text" runat="server" />
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td style="text-align: center;" colspan="2">
                    <a href="#" onclick="pGrabaSeguimientoDetalle();" class="btnNormal"> <span class="add">Agregar</span></a>
                      <a href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnID_SEGUIMIENTO" type="hidden" runat="server" />
    <input id="hdnID_SEGUIMIENTO_DETALLE" type="hidden" runat="server" />
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
