<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="wf_monografico.aspx.vb"
    Inherits="Biblioteca.wf_monografico" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Mantenimiento de Libros</title>
    <link href="css/css_all.css" type="text/css" rel="stylesheet" media="all" />
    <link href="css/css_tabla.css" type="text/css" rel="stylesheet" media="all" />
    <link href="JSCript/JQuery/css/jquery_validationEngine.css" type="text/css" rel="stylesheet" />
    <link href="JSCript/JQuery/css/jquery-ui.css" type="text/css" rel="stylesheet" />

    <script src="JSCript/JQuery/jquery.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery-ui_core.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_widget.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_position.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_ui_autocomplete.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_alphanumeric.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/jquery_validationEngine-es.js" type="text/javascript"></script>

    <script src="JSCript/JQuery/custom.js" type="text/javascript"></script>

    <script type="text/javascript">
        $(function() {
         
   pAutocomplete($("#txtTX_EDITORIAL"), $("#ulEDITORIAL"), "ConsultasJSON.aspx", "EDITORIAL", 1);
            pAutocomplete($("#txtTX_AUTOR"), $("#ulAUTOR"), "ConsultasJSON.aspx", "AUTOR", 2);
            pAutocomplete($("#txtTX_DESCRIPTOR"), $("#ulDESCRIPTOR"), "ConsultasJSON.aspx", "DESCRIPTOR", 2);
/*
            $("#txtTX_COLECCION").autocomplete({
                source: function(request, response) {
                    $.ajax({
                        url: "ConsultasJSON.aspx",
                        dataType: "json",
                        data: {
                            featureClass: "DICCIONARIO3",
                            style: "full",
                            maxRows: 12,
                            name_startsWith: request.term
                        },
                        success: function(data) {
                            response($.map(data.result, function(item) {
                                return {
                                    label: item.label,
                                    value: item.value
                                }
                            }));
                        }
                    });
                },
                minLength: 2,
                select: function(event, ui) {
                    $(this).val(ui.item.label);
                    return false;
                },
                open: function() {
                    $(this).removeClass("ui-corner-all").addClass("ui-corner-top");
                },
                close: function(event, ui) {
                    $(this).removeClass("ui-corner-top").addClass("ui-corner-all");

                }
            });


            $("#txtTX_SERIE").autocomplete({
                source: function(request, response) {
                    $.ajax({
                        url: "ConsultasJSON.aspx",
                        dataType: "json",
                        data: {
                            featureClass: "DICCIONARIO2",
                            style: "full",
                            maxRows: 12,
                            name_startsWith: request.term
                        },
                        success: function(data) {
                            response($.map(data.result, function(item) {
                                return {
                                    label: item.label,
                                    value: item.value
                                }
                            }));
                        }
                    });
                },
                minLength: 2,
                select: function(event, ui) {
                    $(this).val(ui.item.label);
                    return false;
                },
                open: function() {
                    $(this).removeClass("ui-corner-all").addClass("ui-corner-top");
                },
                close: function(event, ui) {
                    $(this).removeClass("ui-corner-top").addClass("ui-corner-all");

                }
                */
            });


           
/*
            $("#chkCOLECCION").bind("click", function() {
                if ($("#chkCOLECCION").is(":checked")) {
                    $("#spaPrefijo").html('a. Colección prefijo');
                    $("#txtSIG_PREFIJO").css("display", "block");
                } else {
                    $("#spaPrefijo").html('a. Colección');
                    $("#txtSIG_PREFIJO").css("display", "none");
                }
            });

        });

*/


        $("#wf_monografico").validationEngine({ promptPosition: "topLeft", scroll: false });
       
        function pAgregarIdioma(obj) {
            var item = "{'value':'" + $(obj).val() + "','label':'" + $("#" + $(obj).attr("id") + " option:selected").text() + "'}";
            _AddItem($("#ulIDIOMA"), eval('(' + item + ')'), 2);
        }

        function pGrabaMaterial(obj) {
            if ($("#wf_monografico").validationEngine('validate') == true) {
                $("#hdnEDITORIAL").val(pGetItems($("#ulEDITORIAL")));
                $("#hdnAUTOR").val(pGetItems($("#ulAUTOR")));
                $("#hdnDESCRIPTOR").val(pGetItems($("#ulDESCRIPTOR")));
                $("#hdnIDIOMA").val(pGetItems($("#ulIDIOMA")));
                $("#hdnBANDERA").val('GRABA');
                obj.disabled = true;
                refresh();
            }
        }


    

        function refresh() { $("#wf_monografico").submit(); };

    </script>

</head>
<body>
    <form defaultfocus="txtClasificacion" id="wf_monografico" method="post" runat="server">
    <div id="divContenido100por">
        <span id="pError" runat="server"></span>
        <table class="tblform">
            <caption>
                Mantenimiento de Libros</caption>
            <tbody>
                <tr>
                    <th>
                        <b>Titulo</b><sup>*</sup>
                    </th>
                    <td colspan="2">
                        <textarea cols="70" rows="32" runat="server" maxlength="500" class="validate[required]"
                            id="txtTX_TITULO"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                        <a href="#" onclick="pAgregarAutor(this,0,1);" class="btnNormal"><span class="add">&nbsp;</span></a><b>Autor</b>
                    </th>
                    <td class="ui-widget" colspan="2">
                        <ul runat="server" id="ulAUTOR" class="tagit">
                        </ul>
                        <input runat="server" id="txtTX_AUTOR" formato="autocompleta" maxlength="100" />
                        <input id="hdnAUTOR" type="hidden" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>Edición</b>
                    </th>
                    <td colspan="2" runat="server">
                        <input id="txtEdicion" type="text" maxlength="30" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th rowspan="3">
                        <b>Descripción&nbsp;Física</b>
                    </th>
                    <th>
                        a.&nbsp;Nro&nbsp;Paginas
                    </th>
                    <td>
                        <input id="txtNumeroPaginas" formato="numero" type="text" maxlength="10" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        b.&nbsp;Tomo
                    </th>
                    <td>
                        <input id="txtTomo" type="text" maxlength="15" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        c.&nbsp;Tipo&nbsp;de&nbsp;medio
                    </th>
                    <td>
                        <select id="cboTipoMedio" runat="server">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th rowspan="3">
                        <b>Pie de Imprenta</b>
                    </th>
                    <th>
                        a. Ciudad
                    </th>
                    <td>
                        <textarea cols="0" rows="0" runat="server" id="txtCiudad" maxlength="80"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                        <a href="#" onclick="pAgregarEditorial(this,0,1);" class="btnNormal"><span class="add">
                            &nbsp;</span></a>b. Editorial
                    </th>
                    <td>
                        <ul runat="server" id="ulEDITORIAL" class="tagit">
                        </ul>
                        <input id="hdnEDITORIAL" type="hidden" runat="server" />
                        <input runat="server" id="txtTX_EDITORIAL" formato="autocompleta" maxlength="100" />
                    </td>
                </tr>
                <tr>
                    <th>
                        c. Año
                    </th>
                    <td>
                        <input id="txtAnoPieImprenta" type="text" maxlength="4" style="width: 50px" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th rowspan="2">
                        <b>Serie</b>
                    </th>
                    <th>
                        a. Nombre de la colección
                    </th>
                    <td>
                        <input runat="server" id="txtTX_COLECCION" maxlength="100"  />
                    </td>
                </tr>
                <tr>
                    <th>
                        b. Numero ó Subserie
                    </th>
                    <td>
                        <input runat="server" id="txtTX_SERIE"  maxlength="100" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>Notas generales</b>
                    </th>
                    <td colspan="2">
                        <textarea cols="0" rows="0" runat="server" maxlength="500" id="txtNotasGenerales"></textarea>
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>ISBN</b>
                    </th>
                    <td colspan="2">
                        <input id="txtISBN" type="text" maxlength="50" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>ISSN</b>
                    </th>
                    <td colspan="2">
                        <input id="txtISSN" type="text" maxlength="12" runat="server" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <a href="#" onclick="pAgregarDescriptor(this,0,1);" class="btnNormal"><span class="add">
                            &nbsp;</span></a><b>Descriptores</b>
                    </th>
                    <td colspan="2">
                        <ul runat="server" id="ulDESCRIPTOR" class="tagit">
                        </ul>
                        <input id="hdnDESCRIPTOR" type="hidden" runat="server" />
                        <input runat="server" id="txtTX_DESCRIPTOR" formato="autocompleta" maxlength="100" />
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>Idioma</b>
                    </th>
                    <td valign="top" colspan="2">
                        <ul runat="server" id="ulIDIOMA" class="tagit">
                        </ul>
                        <input id="hdnIDIOMA" type="hidden" runat="server" />
                        <select runat="server" onchange="pAgregarIdioma(this);" id="cboIDIOMA">
                        </select>
                    </td>
                </tr>
                <tr>
                    <th>
                        <b>Resumen</b>
                    </th>
                    <td colspan="2">
                        <div>
                            <textarea cols="0" rows="0" maxlength="1090" runat="server" id="txtTX_RESUMEN"></textarea>
                        </div>
                    </td>
                </tr>
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="3">
                        <a href="#" onclick="pGrabaMaterial(this);" class="btnNormal"><span class="save">Grabar</span></a><a
                            href="#" onclick="pCancelar();" class="btnNormal"><span class="close">Salir</span></a>
                    </td>
                </tr>
            </tfoot>
        </table>
    </div>
    <input id="hdnID_MATERIAL" type="hidden" runat="server" />
    <input id="hdnCODIGO" type="hidden" runat="server" />
    <input id="hdnBANDERA" type="hidden" runat="server" />
    </form>
</body>
</html>
