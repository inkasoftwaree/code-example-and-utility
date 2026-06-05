Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Text
Imports JNE.UTILITARIO.Funciones
Imports System.IO

Public Class BL_RPT_BOL_MATERIAL
    Inherits BL_BASE
    Public Function Publicacion_Periodica(ByVal ID_MATERIAL As Integer) As String
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim sb As New StringBuilder("")
        Try
            BE_MATERIAL.ID_MATERIAL = ID_MATERIAL
            BE_MATERIAL = BL_MATERIAL.ID(BE_MATERIAL)
            sb.Append(Publicacion_Periodica(BE_MATERIAL))
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Function

    Public Function Articulo_Periodistico(ByVal ID_MATERIAL As Integer) As String
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim sb As New StringBuilder("")
        Try
            BE_MATERIAL.ID_MATERIAL = ID_MATERIAL
            BE_MATERIAL = BL_MATERIAL.ID(BE_MATERIAL)
            sb.Append(Articulo_Periodistico(BE_MATERIAL))
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Function

    Public Function Material_Monografico(ByVal ID_MATERIAL As Integer) As String
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim sb As New StringBuilder("")
        Try
            BE_MATERIAL.ID_MATERIAL = ID_MATERIAL
            BE_MATERIAL = BL_MATERIAL.ID(BE_MATERIAL)
            sb.Append(Material_Monografico(BE_MATERIAL))
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Function

    Public Function Articulo_Periodistico(ByVal BE_MATERIAL As BE.BE_MATERIAL) As String
        Dim sb As StringBuilder = New StringBuilder

        Dim qt_filas As Integer = 0
        Try
            sb.Append("<table class='tbl'><tbody>")

            If Not Dame_Texto(BE_MATERIAL.TX_SIGNATURA_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Signatura") & "</th><td>" & BE_MATERIAL.TX_SIGNATURA_MATERIAL & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_TITULO_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Titulo") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_TITULO_MATERIAL) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_AUTOR_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Autor") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_AUTOR_MATERIAL) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_FUENTE) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Fuente") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_FUENTE & ", Seccion : " & BE_MATERIAL.TX_SECCION & ", URL: " & BE_MATERIAL.TX_URL_FUENTE) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.FE_PUBLICACION) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Fecha publicación: ") & "</th>")
                sb.Append("<td>" & Traslado(Fecha(BE_MATERIAL.FE_PUBLICACION)) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            Dim TX_PIE As String = ""
            If Not Dame_Texto(BE_MATERIAL.PIE_TX_CIUDAD) Is Nothing Then
                TX_PIE = "Ciudad: " & BE_MATERIAL.PIE_TX_CIUDAD
            End If
            If Not Dame_Texto(BE_MATERIAL.TX_EDITORIAL) Is Nothing Then
                TX_PIE = TX_PIE & "&nbsp;&nbsp;&nbsp;Editorial: " & BE_MATERIAL.TX_EDITORIAL
            End If
            If Not Dame_Texto(BE_MATERIAL.PIE_TX_ANO) Is Nothing Then
                TX_PIE = TX_PIE & "&nbsp;&nbsp;&nbsp;Año: " & BE_MATERIAL.PIE_TX_ANO
            End If
            'No se muestra en el boletin
            If TX_PIE <> "" Then
                sb.Append("<tr>")
                sb.Append("<th>Pie&nbsp;Imprenta</th>")
                sb.Append("<td>" & Traslado(TX_PIE) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_DESCRIPTOR) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Descriptores") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_DESCRIPTOR) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_RESUMEN) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Resumen") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_RESUMEN) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            'If dame_texto(dr("est_caratula").ToString = "A" And Todos_Los_Campos_ = True Then
            '    sb.Insert(30, "<td rowspan=""" & qt_filas & """ ><div style=""WIDTH: 140px; HEIGHT: 140px; TEXT-ALIGN: center;"" ><img src=""Controles/lst_image_caratula.aspx?id_material=" & dame_texto(dr("id_materi").ToString & """ /><div></td>")
            'End If

            sb.Append("</tbody></table>")
            Return sb.ToString
        Catch ex As Exception
            Throw ex
            'Finally
            '    Material = Nothing
            '    BL_Material = Nothing
        End Try
    End Function

    Public Function Material_Monografico(ByVal BE_MATERIAL As BE.BE_MATERIAL) As String
        Dim sb As StringBuilder = New StringBuilder
        Dim tx_caratula As String = ""
        Dim qt_filas As Integer = 0
        Try
            sb.Append("<table class='tbl'><tbody>")

            If Not Dame_Texto(BE_MATERIAL.TX_SIGNATURA_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Signatura") & "</th><td>" & BE_MATERIAL.TX_SIGNATURA_MATERIAL & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_TITULO_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Titulo") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_TITULO_MATERIAL) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_AUTOR_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Autor") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_AUTOR_MATERIAL) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            Dim TX_PIE As String = ""
            If Not Dame_Texto(BE_MATERIAL.PIE_TX_CIUDAD) Is Nothing Then
                TX_PIE = "Ciudad: " & BE_MATERIAL.PIE_TX_CIUDAD
            End If
            If Not Dame_Texto(BE_MATERIAL.TX_EDITORIAL) Is Nothing Then
                TX_PIE = TX_PIE & "&nbsp;&nbsp;&nbsp;Editorial: " & BE_MATERIAL.TX_EDITORIAL
            End If
            If Not Dame_Texto(BE_MATERIAL.PIE_TX_ANO) Is Nothing Then
                TX_PIE = TX_PIE & "&nbsp;&nbsp;&nbsp;Año: " & BE_MATERIAL.PIE_TX_ANO
            End If
            'No se muestra en el boletin
            If TX_PIE <> "" Then
                sb.Append("<tr>")
                sb.Append("<th>Pie&nbsp;Imprenta</th>")
                sb.Append("<td>" & Traslado(TX_PIE) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            Dim tx_descripcion_fisica As String = ""
            If Not Dame_Texto(BE_MATERIAL.DES_TX_PAG) Is Nothing Then
                tx_descripcion_fisica = BE_MATERIAL.DES_TX_PAG & " páginas"
            End If
            If Not Dame_Texto(BE_MATERIAL.DES_TX_TOMO) Is Nothing Then
                tx_descripcion_fisica = tx_descripcion_fisica & "&nbsp;&nbsp;&nbsp;Tomo: " & BE_MATERIAL.DES_TX_TOMO
            End If
            If Not Dame_Texto(BE_MATERIAL.TX_TIPO_MEDIO) Is Nothing Then
                tx_descripcion_fisica = tx_descripcion_fisica & "&nbsp;&nbsp;&nbsp;Medio: " & BE_MATERIAL.TX_TIPO_MEDIO
            End If
            If Not Dame_Texto(BE_MATERIAL.TX_IDIOMA) Is Nothing Then
                tx_descripcion_fisica = tx_descripcion_fisica & "&nbsp;&nbsp;&nbsp;Idioma: " & BE_MATERIAL.TX_IDIOMA
            End If

            If tx_descripcion_fisica <> "" Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Descripción&nbsp;Física") & "</th>")
                sb.Append("<td>" & Traslado(tx_descripcion_fisica) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_EDICION) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Edición") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_EDICION) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            Dim TX_COLECCCION As String = ""
            If Not Dame_Texto(BE_MATERIAL.SER_TX_NOM_COL) Is Nothing Then
                TX_COLECCCION = "Colección: " & Traslado(BE_MATERIAL.SER_TX_NOM_COL)
            End If
            If Not Dame_Texto(BE_MATERIAL.SER_TX_SUBSER) Is Nothing Then
                TX_COLECCCION = TX_COLECCCION & "   Subserie: " & Traslado(BE_MATERIAL.SER_TX_SUBSER)
            End If

            If TX_COLECCCION.Trim <> "" Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Serie") & "</th>")
                sb.Append("<td>" & Traslado(TX_COLECCCION) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_NOT_GEN) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Notas&nbsp;Generales") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_NOT_GEN) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.tx_isbn) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("ISBN") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.tx_isbn) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.tx_issn) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("ISSN") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.tx_issn) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_DESCRIPTOR) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Descriptores") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_DESCRIPTOR) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            If Not Dame_Texto(BE_MATERIAL.TX_RESUMEN) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Resumen") & "</th>")
                sb.Append("<td>" & Traslado(BE_MATERIAL.TX_RESUMEN) & "</td>")
                sb.Append("</tr>")
                qt_filas = qt_filas + 1
            End If

            'If dame_texto(dr("est_caratula").ToString = "A" And Todos_Los_Campos_ = True Then
            '    sb.Insert(30, "<td rowspan=""" & qt_filas & """ ><div style=""WIDTH: 140px; HEIGHT: 140px; TEXT-ALIGN: center;"" ><img src=""Controles/lst_image_caratula.aspx?id_material=" & dame_texto(dr("id_materi").ToString & """ /><div></td>")
            'End If

            sb.Append("</tbody></table>")
            Return sb.ToString
        Catch ex As Exception
            Throw ex
            'Finally
            '    Material = Nothing
            '    BL_Material = Nothing
        End Try
    End Function

    Public Function Publicacion_Periodica(ByVal BE_MATERIAL As BE.BE_MATERIAL) As String
        Dim sb As StringBuilder = New StringBuilder
        sb.Append("<table class=""tbl"" ><tbody>")

        If Not Dame_Texto(BE_MATERIAL.TX_TITULO_MATERIAL) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Titulo") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_MATERIAL.TX_TITULO_MATERIAL)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_MATERIAL.PIE_TX_CIUDAD) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Lugar") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_MATERIAL.PIE_TX_CIUDAD)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_MATERIAL.TX_PERIODICIDAD) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Periodicidad") & "</th>")
            sb.Append("<td>" & Traslado(BE_MATERIAL.TX_PERIODICIDAD) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_MATERIAL.PUB_PERIODICA_TX_EDITOR) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Editor") & "</th>")
            sb.Append("<td>" & Traslado(BE_MATERIAL.PUB_PERIODICA_TX_EDITOR) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_MATERIAL.tx_issn) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("ISSN") & "</th>")
            sb.Append("<td>" & Traslado(BE_MATERIAL.tx_issn) & "</td>")
            sb.Append("</tr>")
        End If
        If Not Dame_Texto(BE_MATERIAL.TX_ISSN) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("ISSN") & "</th>")
            sb.Append("<td>" & Traslado(BE_MATERIAL.TX_ISSN) & "</td>")
            sb.Append("</tr>")
        End If
        If BE_MATERIAL.NU_ADQUISICION > 0 Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Adquisición") & "</th>")
            sb.Append("<td>" & Traslado(String.Concat("N°  ", BE_MATERIAL.NU_ADQUISICION.ToString("000000"), "-", BE_MATERIAL.TX_ANO, ", Periodo: ", BE_MATERIAL.TX_PERIODO)) & "</td>")
            sb.Append("</tr>")
        End If
        sb.Append("</tbody></table>")
        Return sb.ToString
    End Function

End Class