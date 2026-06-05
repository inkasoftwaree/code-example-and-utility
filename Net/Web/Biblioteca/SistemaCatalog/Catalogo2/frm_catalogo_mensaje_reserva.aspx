<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="frm_catalogo_mensaje_reserva.aspx.vb"
    Inherits="Catalogo2.frm_catalogo_mensaje_reserva" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mensaje</title>  
    <link href="Estilo/cssBase.css" type="text/css" rel="stylesheet" media="all" />
    <link href="Estilo/cssTablas.css" type="text/css" rel="stylesheet" media="all" />

    <script type="text/javascript">
			function p_Cerrar(){window.close();}
    </script>

</head>
<body>
    <form id="frm_catalogo_mensaje_reserva" method="post" runat="server">
    <img src="Imagenes/cabecera_catalogo.png" alt="Logo" /><br>
    <div style="text-align: center" runat="server" id="divContenido100por">
        <p>
            Gracias por utilizar el servicio de Reservas.&nbsp;El Material esta disponible antes
            de las 24 horas desde que realizo la reserva.</p>
        <input type="button" id="btn_aceptar" value="Cerrar" class="submit" onclick="p_Cerrar();">
    </div>
    <div id="divTitulo100por" runat="server">
        Biblioteca del Jurado Nacional de Elecciones</div>
    </form>
</body>
</html>
