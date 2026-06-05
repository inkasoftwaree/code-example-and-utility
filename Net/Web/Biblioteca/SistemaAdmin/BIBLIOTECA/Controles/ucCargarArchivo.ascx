<%@ Control Language="vb" AutoEventWireup="false" CodeBehind="ucCargarArchivo.ascx.vb"
    Inherits="Biblioteca.ucCargarArchivo" %>

<script type="text/javascript">
    function pAdjuntarArchivo() {
        $("#<%=hdnBANDERA.ClientID%>").val("CARGARARCHIVO");
        refresh();
    }

    function pArchivoSeleccionado(obj) {
        if ($("#<%=filCARGA.ClientID%>").val().length > 1) {
            $("#btnAdjuntarArchivo").css("display", "block");
        } else {
            $("#btnAdjuntarArchivo").css("display", "none");
        }

    }
    function pEliminarImagen() {
        if (confirm("Esta seguro(a) de eliminar la imagen?")) {
            $("#<%=hdnBANDERA.ClientID%>").val("ELIMINAIMAGEN");
            refresh();
        }
    }

    $(function() {
        $.superbox.settings = {
            boxId: "superbox", // Id attribute of the "superbox" element
            boxClasses: "", // Class of the "superbox" element
            overlayOpacity: .8, // Background opaqueness
            boxWidth: "600", // Default width of the box
            boxHeight: "400", // Default height of the box
            loadTxt: "Cargando...", // Loading text
            closeTxt: "Cerrar", // "Close" button text
            prevTxt: "Previous", // "Previous" button text
            nextTxt: "Next" // "Next" button text
        };
        $.superbox();
    });

</script>

<span runat="server" id="spaAdjuntar">
    <input type="file"  title="Seleccionar" onchange="pArchivoSeleccionado(this);" accept="image/jpg, Adobe/pdf"
        id="filCARGA" runat="server" /><a href="#" id="btnAdjuntarArchivo" style="display: none;"
            onclick="pAdjuntarArchivo();" class="btnNormal"><span class="save">&nbsp;</span></a>
</span><span runat="server" id="spaEliminar"><a href="#" id="superbox" runat="server"
    rel="superbox[image][500x200]" class="btnNormal"><span runat="server" id="spaTIPO_ARCHIVO">
        Ver</span></a><a href="#" title="Eliminar" onclick="pEliminarImagen();" class="btnNormal"><span title="Eliminar"
            class="delete">&nbsp;</span></a> </span>
<br /><br />
<img runat="server" src="" style="width: 110px; height: 110px" id="imgCARATULA" alt="Caratula" />
<input type="hidden" id="hdnBANDERA" runat="server" />
