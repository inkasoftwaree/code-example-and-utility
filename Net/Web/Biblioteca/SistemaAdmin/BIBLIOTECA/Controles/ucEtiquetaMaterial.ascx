<%@ Control Language="vb" AutoEventWireup="false" CodeBehind="ucEtiquetaMaterial.ascx.vb"
    Inherits="Biblioteca.ucEtiquetaMaterial" %>
<table runat="server" id="tblMONOGRAFICO" class="tblform">
    <tbody>
        <tr>
            <th>
                Codigo
            </th>
            <th colspan="2">
                Titulo Libro
            </th>
            <th colspan="2">
                Autor
            </th>
        </tr>
        <tr>
            <td id="tdID_MATERIAL_MONOGRAFICO" runat="server">
            </td>
            <td colspan="2" id="tdTITULO_MONOGRAFICO" runat="server">
            </td>
            <td colspan="2" id="tdAUTOR" runat="server">
            </td>
        </tr>
        <tr runat="server" id="trADQUISICION_MONOGRAFICO_1">
            <th rowspan="2">
                Adquisición
            </th>
            <th>
                Número
            </th>
            <td id="tdNU_ADQUISICION_L" runat="server">
            </td>
            <th>
                Fecha
            </th>
            <td id="tdFE_ADQUISICION_L" runat="server">
            </td>
        </tr>
        <tr runat="server" id="trADQUISICION_MONOGRAFICO_2">
            <th>
                Ubicación
            </th>
            <td colspan="3" id="tdTX_UBICACION_L" runat="server">
            </td>
        </tr>
    </tbody>
</table>
<table runat="server" id="tblPUBLICACION" class="tblform">
    <tbody>
        <tr>
            <th>
                Codigo
            </th>
            <th>
                Titulo Publicación Periodica
            </th>
            <th colspan="3">
                Editor
            </th>
        </tr>
        <tr>
            <td id="tdID_MATERIAL_PUBLICACION" runat="server">
            </td>
            <td id="tdTITULO_PUBLICACION" runat="server">
            </td>
            <td colspan="3" id="tdEDITOR" runat="server">
            </td>
        </tr>
        <tr>
            <th>
                Lugar
            </th>
            <td id="tdLUGAR" runat="server">
            </td>
            <th>
                Periodicidad
            </th>
            <td colspan="2" id="tdPERIODICIDAD" runat="server">
            </td>
        </tr>
        <tr runat="server" id="trADQUISICION_PUBLICACION_1">
            <th rowspan="2">
                Adquisición
            </th>
            <th>
                Número
            </th>
            <td id="tdNU_ADQUISICION_PP" runat="server">
            </td>
            <th>
                Año
            </th>
            <td id="tdTX_ANO_PP" runat="server">
            </td>
        </tr>
        <tr runat="server" id="trADQUISICION_PUBLICACION_2">
            <th>
                Periodo
            </th>
            <td id="tdPERIODO_PP" runat="server">
            </td>
            <th>
                Ubicación
            </th>
            <td id="tdTX_UBICACION_PP" runat="server">
            </td>
        </tr>
    </tbody>
</table>
