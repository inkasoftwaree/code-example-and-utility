Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Text
Imports JNE.UTILITARIO.Funciones
Public Class BL_RPT_BOL_ANALITICO
    Inherits BL_BASE
  
    Public Function Analisis_Publicacion_Periodica(ByVal ID_ANALITICO As Integer) As String
        Dim BL_ANALITICO As New BL.BL_ANALITICO
        Dim BE_ANALITICO As New BE.BE_ANALITICO
        Dim sb As New StringBuilder("")
        Try
            BE_ANALITICO.ID_ANALITICO = ID_ANALITICO
            BE_ANALITICO = BL_ANALITICO.ID(BE_ANALITICO)
            sb.Append(Analisis_Publicacion_Periodica(BE_ANALITICO))
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        Finally
            BL_ANALITICO.Dispose()
            BL_ANALITICO = Nothing
            BE_ANALITICO.Dispose()
            BE_ANALITICO = Nothing
        End Try
    End Function

    Public Function Analisis_Monografico(ByVal ID_ANALITICO As Integer) As String
        Dim BL_ANALITICO As New BL.BL_ANALITICO
        Dim BE_ANALITICO As New BE.BE_ANALITICO
        Dim sb As New StringBuilder("")
        Try
            BE_ANALITICO.ID_ANALITICO = ID_ANALITICO
            BE_ANALITICO = BL_ANALITICO.ID(BE_ANALITICO)
            sb.Append(Analisis_Monografico(BE_ANALITICO))
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        Finally
            BL_ANALITICO.Dispose()
            BL_ANALITICO = Nothing
            BE_ANALITICO.Dispose()
            BE_ANALITICO = Nothing
        End Try
    End Function

    Public Function Analisis_Monografico(ByVal BE_ANALITICO As BE.BE_ANALITICO) As String
        Dim sb As StringBuilder = New StringBuilder
        sb.Append("<table class=""tbl"" ><tbody>")
        If Not Dame_Texto(BE_ANALITICO.TX_TITULO_ANALITICO) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Título") & "</th>")
            sb.Append("<td>" & Traslado(BE_ANALITICO.TX_TITULO_ANALITICO) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_AUTOR_ANALITICO) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Autor") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_AUTOR_ANALITICO)) & "</td>")
            sb.Append("</tr>")
        End If

        If Dame_Entero(BE_ANALITICO.NU_PAGINA_INI) > 0 And Dame_Entero(BE_ANALITICO.NU_PAGINA_FIN) > 0 Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Páginas") & "</th>")
            sb.Append("<td> del " & Dame_Texto(BE_ANALITICO.NU_PAGINA_INI) & " al " & Dame_Texto(BE_ANALITICO.NU_PAGINA_FIN) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_RESUMEN) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Resumen") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_RESUMEN)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_DESCRIPTOR) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Descriptores") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_DESCRIPTOR)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_TITULO_MATERIAL) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>EN</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_TITULO_MATERIAL)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_AUTOR_MATERIAL) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Autor Monográfico") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_AUTOR_MATERIAL)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_SIGNATURA_MATERIAL) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Signatura") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_SIGNATURA_MATERIAL)) & "</td>")
            sb.Append("</tr>")
        End If
        sb.Append("</tbody></table>")
        Return sb.ToString
    End Function

    Public Function Analisis_Publicacion_Periodica(ByVal BE_ANALITICO As BE.BE_ANALITICO) As String
        Dim sb As StringBuilder = New StringBuilder
        sb.Append("<table class=""tbl"" ><tbody>")
        If Not Dame_Texto(BE_ANALITICO.TX_TITULO_MATERIAL) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Titulo Publicación periódica") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_TITULO_MATERIAL)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.PIE_TX_CIUDAD) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Lugar") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.PIE_TX_CIUDAD)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_PERIODICIDAD) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Periodicidad") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_PERIODICIDAD)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.PUB_PERIODICA_TX_EDITOR) Is Nothing Then
            sb.Append("<tr>")
            sb.Append("<th>" & Traslado("Editor") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.PUB_PERIODICA_TX_EDITOR)) & "</td>")
            sb.Append("</tr>")
        End If

        sb.Append("<tr >")
        sb.Append("<th>ISSN</th>")
        sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_ISSN)) & "</td>")
        sb.Append("</tr>")

        sb.Append("<tr >")
        sb.Append("<th>" & Traslado("Adquisición") & "</th>")
        sb.Append("<td>" & Traslado("N° " & Dame_Texto(BE_ANALITICO.NU_ADQUISICION) & "   Periodo: " & Dame_Texto(BE_ANALITICO.TX_PERIODO)) & "</td>")
        sb.Append("</tr>")

        If Not Dame_Texto(BE_ANALITICO.TX_TITULO_ANALITICO) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Titulo analisis Publicación periódica") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_TITULO_ANALITICO)) & "</td>")
            sb.Append("</tr>")
        End If

        If Dame_Entero(BE_ANALITICO.NU_PAGINA_INI) > 0 And Dame_Entero(BE_ANALITICO.NU_PAGINA_FIN) > 0 Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Páginas") & "</th>")
            sb.Append("<td> del " & Dame_Texto(BE_ANALITICO.NU_PAGINA_INI) & " al " & Dame_Texto(BE_ANALITICO.NU_PAGINA_FIN) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_AUTOR_ANALITICO) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Autor") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_AUTOR_ANALITICO)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_DESCRIPTOR) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Descriptores") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_DESCRIPTOR)) & "</td>")
            sb.Append("</tr>")
        End If

        If Not Dame_Texto(BE_ANALITICO.TX_RESUMEN) Is Nothing Then
            sb.Append("<tr >")
            sb.Append("<th>" & Traslado("Resumen") & "</th>")
            sb.Append("<td>" & Traslado(Dame_Texto(BE_ANALITICO.TX_RESUMEN)) & "</td>")
            sb.Append("</tr>")
        End If
        sb.Append("</tbody></table>")
        Return sb.ToString
    End Function



End Class