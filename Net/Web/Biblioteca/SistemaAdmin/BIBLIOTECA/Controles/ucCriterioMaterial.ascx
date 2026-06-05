<%@ Control Language="vb" AutoEventWireup="false" CodeBehind="ucCriterioMaterial.ascx.vb"
    Inherits="Biblioteca.ucCriterioMaterial" %>

<script type="text/javascript">

    $(function() {
    $("#<%=chkTIPO_MATERIAL.ClientID%>,#<%=chkRANGO.ClientID%>,#<%=chkFECHA.ClientID%>,#<%=chkUBICACION.ClientID%>,#<%=chkTIPO_ANALISIS.ClientID%>").bind("click", function() {
            if ($("#<%=chkTIPO_MATERIAL.ClientID%>").is(":checked")) {
                $("#<%=cboTIPO_MATERIAL.ClientID%>").css("display", "block");
            } else {
                $("#<%=cboTIPO_MATERIAL.ClientID%>").css("display", "none");
            }

            if ($("#<%=chkTIPO_ANALISIS.ClientID%>").is(":checked")) {
                $("#<%=cboTIPO_ANALISIS.ClientID%>").css("display", "block");
            } else {
                $("#<%=cboTIPO_ANALISIS.ClientID%>").css("display", "none");
            }

            if ($("#<%=chkRANGO.ClientID%>").is(":checked")) {
                $("#<%=divRANGO_CODIGO.ClientID%>").css("display", "block");
            } else {
                $("#<%=divRANGO_CODIGO.ClientID%>").css("display", "none");
            }
            if ($("#<%=chkFECHA.ClientID%>").is(":checked")) {
                $("#<%=divFECHA.ClientID%>").css("display", "block");
            } else {
                $("#<%=divFECHA.ClientID%>").css("display", "none");
            }
            if ($("#<%=chkUBICACION.ClientID%>").is(":checked")) {
                $("#<%=cboUBICACION.ClientID%>").css("display", "block");
            } else {
                $("#<%=cboUBICACION.ClientID%>").css("display", "none");
            }
        });
    });

    function pBuscarCriterio(obj) {
        $(obj).attr("disabled","true");
        $("#<%=hdnBANDERA.ClientID%>").val("BUSCA");
        refresh();
    }
</script>

<table summary="Busqueda" class="tblbusca">
    <caption>
        Buscar Material</caption>
    <tr>
        <th rowspan="6" width="95px">
            <b>Buscar por ...</b>
        </th>
        <th style="width: 220px">
            <input type="checkbox" id="chkTIPO_MATERIAL" runat="server" />Tipo de Material
        </th>
        <td>
            <select style="display: none;" runat="server" id="cboTIPO_MATERIAL">
                <option value="01">Material Monográfico</option>
                <option value="02">Artículo Periodistico</option>
                <option value="03">Publicación Periodica</option>
            </select>
        </td>
    </tr>
    <tr runat="server" id="trANALISIS">
        <th>
            <input type="checkbox" id="chkTIPO_ANALISIS" runat="server" />Tipo&nbsp;de&nbsp;Analísis&nbsp;Monografico
        </th>
        <td>
            <select style="display: none;" runat="server" id="cboTIPO_ANALISIS">
                <option value="04">Analisis Monografico</option>
                <option value="05">Analisis Publicación Periodica</option>
            </select>
        </td>
    </tr>
    <tr>
        <th>
            <input type="checkbox" id="chkRANGO" runat="server" />Rango de Codigo
        </th>
        <td>
            <div style="display: none;" runat="server" id="divRANGO_CODIGO">
                <em>Rango Inicial</em>
                <input type="text" maxlength="5" formato="numero" id="txt_rango_ini" runat="server" />
                <em>Rango Final</em>
                <input type="text" maxlength="5" id="txt_rango_fin" formato="numero" runat="server" />
            </div>
        </td>
    </tr>
    <tr>
        <th>
            <input type="checkbox" id="chkFECHA" runat="server" />Fecha&nbsp;de&nbsp;ingreso
        </th>
        <td>
            <div style="display: none;" runat="server" id="divFECHA">
                <em>del</em>
                <input id="txtFeIni" formato="fecha" type="text" runat="server" />
                <em>al</em>
                <input id="txtFeFin" formato="fecha" type="text" runat="server" />
            </div>
        </td>
    </tr>
    <tr>
        <th>
            <input type="checkbox" id="chkUBICACION" runat="server" />Ubicación
        </th>
        <td>
            <select style="display: none;" id="cboUBICACION" runat="server">
            </select>
        </td>
    </tr>
    <tr>
        <th>
            Criterio
        </th>
        <td>
            <select runat="server" id="cboOPCION">
                <option>Titulo</option>
                <option>Autor</option>
                <option>Descriptor</option>
                <option>Ciudad</option>
                <option>Editorial</option>
                <option>Signatura</option>
                <option>Todos los campos</option>
            </select>
            <input class="validate[required] text-input" type="text" id="txtBUSCA" maxlength="100"
                formato="buscar" onkeypress="pkeyAcepta();" runat="server" />
        </td>
    </tr>
    <tfoot>
        <tr>
            <td colspan="3" align="center">
                <a href="#" onclick="pBuscarCriterio(this);" class="btnNormal"><span class="search">Buscar</span></a>
            </td>
        </tr>
    </tfoot>
</table>
<input type="hidden" id="hdnBANDERA" runat="server" />
