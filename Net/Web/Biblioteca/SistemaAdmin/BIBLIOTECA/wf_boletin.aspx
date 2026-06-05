<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_boletin.aspx.vb" Inherits="Biblioteca.wf_boletin" %>

<%@ Register Src="Controles/us_Menus.ascx" TagName="us_Menus" TagPrefix="uc1" %>
<%@ Register Src="Controles/ucCriterioMaterial.ascx" TagName="ucCriterioMaterial"
    TagPrefix="uc2" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Reporte de Boletines</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_paginacion.css" type="text/css" rel="stylesheet" />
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

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">

 
        function pMostrarBoletin() {
            window.open("wf_boletin_rpt.aspx", "Boletin");
        }

        function p_Actualiza_Campo() {
            var largo = 800;
            var altura = 600;
            var top = (screen.height - altura) / 2;
            var izquierda = (screen.width - largo) / 2;
            var propiedades = "top=" + top + ",left=" + izquierda + ",toolbar=no,location=no, menubar=no,scrollbars,status, resizable=no,width=" + largo + ",height=" + altura;
            //1=Monografico,2=Articulo,3=Publicacion Periodica
            nuevaVentana = window.open("wf_boletin_campos.aspx", "CEDIE", propiedades);
            nuevaVentana.focus();
        }

        function refresh() { $("#wf_boletin").submit(); }	
    </script>

</head>
<body>
    <form defaultfocus="txtBUSCA" id="wf_boletin" method="post" runat="server">
    <div runat="server" id="EncabezadoPagina">
        <uc1:us_Menus ID="Us_Menus1" runat="server" EnableViewState="False"></uc1:us_Menus>
    </div>
    <div id="divContenido800">
        <span id="pError" runat="server"></span>
        <uc2:ucCriterioMaterial ID="ucCriterioMaterial1" runat="server" />
    </div>
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
