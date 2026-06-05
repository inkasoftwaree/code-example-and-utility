Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA, UTILITARIO
Imports System.Text
Public Class BL_RPT_BOL_ANALITICO
    Inherits BL_BASE
    Private DATA As DA_RPT_BOL_ANALITICO
    Private Campos_del_Reporte_ As New BE_OPCIONES_BOLETIN
    Private Todos_Los_Campos_ As Boolean = False

    Public Property Todos_Los_Campos() As Boolean
        Get
            Return Todos_Los_Campos_
        End Get
        Set(ByVal Value As Boolean)
            Todos_Los_Campos_ = Value
        End Set
    End Property

    Public WriteOnly Property Campos_del_Reporte() As BE_OPCIONES_BOLETIN
        Set(ByVal Value As BE_OPCIONES_BOLETIN)
            If Not Value Is Nothing Then
                Campos_del_Reporte_ = Value
            Else
                Campos_del_Reporte_ = New BE_OPCIONES_BOLETIN
            End If
        End Set
    End Property

    Public Function lst_para_boletin(ByVal BE_ANALITICO As BE_ANALITICO) As StringBuilder
        Dim data As New DA_RPT_BOL_ANALITICO
        Dim I As Integer = 0
        Try
            Dim sb As New StringBuilder("")
            Dim fl_Material_Analitico As Boolean = False
            Dim fl_Material_Analisis_Publicacion_Periodica As Boolean = False
            Dim _RESULTADO As List(Of BE_ANALITICO) = LST(BE_ANALITICO)
            _RESULTADO.Sort(New Sorter(Of BE_ANALITICO)("ID_TIPO_MATERIAL, ID_ANALITICO DESC"))
            If _RESULTADO.Count > 0 Then
                For I = 0 To _RESULTADO.Count - 1
                    Dim _ITEM As BE_ANALITICO = _RESULTADO.Item(I)
                    If _ITEM.ID_TIPO_MATERIAL.Equals(4) And fl_Material_Analitico = False Then
                        sb.Append(Traslado("<h1>" & Traslado("Analisís Monográfico") & "</h1>"))
                        fl_Material_Analitico = True
                    ElseIf _ITEM.ID_TIPO_MATERIAL.Equals(5) And fl_Material_Analisis_Publicacion_Periodica = False Then
                        sb.Append(Traslado("<h1>" & Traslado("Analísis Publicación Periodica") & "</h1>"))
                        fl_Material_Analisis_Publicacion_Periodica = True
                    End If

                    If _ITEM.ID_TIPO_MATERIAL.Equals(4) Then
                        sb.Append(Analisis_Monografico(_ITEM))
                    ElseIf _ITEM.ID_TIPO_MATERIAL.Equals(5) Then
                        sb.Append(Analisis_Publicacion_Periodica(_ITEM))
                    End If
                    sb.Append("<br />")
                Next
            End If
            Return sb
        Catch ex As Exception
            Throw ex
        Finally
            data.Dispose()
            data = Nothing
        End Try
    End Function

    Public Function Analisis_Monografico(ByVal _ITEM As BE_ANALITICO) As String
        Dim sb As StringBuilder = New StringBuilder
        Try
            sb.Append("<table class=""tbl"" ><tbody>")
            If Not Dame_Texto(_ITEM.TX_TITULO_ANALITICO) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Título") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_TITULO_ANALITICO) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_AUTOR_ANALITICO) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Autor") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_AUTOR_ANALITICO) & "</td>")
                sb.Append("</tr>")
            End If

            If Dame_Entero(_ITEM.NU_PAGINA_INI) > 0 Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Páginas") & "</th>")
                sb.Append("<td> del " & _ITEM.NU_PAGINA_INI & " al " & _ITEM.NU_PAGINA_FIN & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_RESUMEN) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Resumen") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_RESUMEN) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_DESCRIPTOR) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Descriptores") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_DESCRIPTOR) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_TITULO_MATERIAL) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>EN</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_TITULO_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_AUTOR_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Autor Monográfico") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_AUTOR_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_SIGNATURA_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Signatura") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_SIGNATURA_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If

            sb.Append("</tbody></table>")
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Analisis_Publicacion_Periodica(ByVal _ITEM As BE_ANALITICO) As String
        Dim sb As StringBuilder = New StringBuilder
        Try
            sb.Append("<table class=""tbl"" ><tbody>")
            If Not Dame_Texto(_ITEM.TX_TITULO_MATERIAL) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Título Publicación periódica") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_TITULO_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.PIE_TX_CIUDAD) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Lugar") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.PIE_TX_CIUDAD) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.TX_PERIODICIDAD) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Periodicidad") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_PERIODICIDAD) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.PUB_PERIODICA_TX_EDITOR) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Editor") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.PUB_PERIODICA_TX_EDITOR) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.TX_ISSN) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>ISSN</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_ISSN) & "</td>")
                sb.Append("</tr>")
            End If

            If Dame_Entero(_ITEM.NU_ADQUISICION) > 0 Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Adquisición") & "</th>")
                sb.Append("<td>" & Traslado(String.Concat("N° ", _ITEM.NU_ADQUISICION.ToString("000000"), "-", _ITEM.TX_ANO, ", Periodo: ", _ITEM.TX_PERIODO)) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_TITULO_ANALITICO) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Título Análisis Publicación Periódica") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_TITULO_ANALITICO) & "</td>")
                sb.Append("</tr>")
            End If

            If Dame_Entero(_ITEM.NU_PAGINA_INI) > 0 Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Páginas") & "</th>")
                sb.Append("<td> del " & _ITEM.NU_PAGINA_INI & " al " & _ITEM.NU_PAGINA_FIN & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_AUTOR_ANALITICO) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Autor") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_AUTOR_ANALITICO) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_DESCRIPTOR) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Descriptores") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_DESCRIPTOR) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.TX_RESUMEN) Is Nothing Then
                sb.Append("<tr >")
                sb.Append("<th>" & Traslado("Resumen") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_RESUMEN) & "</td>")
                sb.Append("</tr>")
            End If

            sb.Append("</tbody></table>")
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function LST(ByVal BE_ANALITICO As BE_ANALITICO) As List(Of BE_ANALITICO)
        Dim _RESULTADO As New List(Of BE_ANALITICO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim DR As SqlDataReader = Nothing
        Try
            DR = DATA.LST(CN, BE_ANALITICO)
            While DR.Read
                Dim _ITEM As New BE_ANALITICO
                _ITEM.ID_ANALITICO = Dame_Entero(DR("ID_ANALITICO"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(DR("ID_TIPO_MATERIAL"))
                _ITEM.TX_TITULO_ANALITICO = Dame_Texto(DR("TX_TITULO_ANALITICO"))
                _ITEM.NU_PAGINA_INI = Dame_Entero(DR("NU_PAG_INI"))
                _ITEM.NU_PAGINA_FIN = Dame_Entero(DR("NU_PAG_FIN"))
                _ITEM.TX_RESUMEN = Dame_Texto(DR("TX_RESUMEN"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(DR("TX_DESCRIPTOR_ANALITICO"))
                _ITEM.ID_MATERIAL = Dame_Entero(DR("ID_MATERIAL"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(DR("TX_AUTOR_MATERIAL"))
                _ITEM.TX_AUTOR_ANALITICO = Dame_Texto(DR("TX_AUTOR_ANALITICO"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(DR("TX_TIPO_ANALITICO"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(DR("TX_TITULO_MATERIAL"))
                _ITEM.TX_SIGNATURA_MATERIAL = Dame_Texto(DR("TX_SIGNATURA"))
                _ITEM.PIE_TX_CIUDAD = Dame_Texto(DR("PIE_TX_CIUDAD"))
                _ITEM.PUB_PERIODICA_TX_EDITOR = Dame_Texto(DR("PUB_PERIODICA_TX_EDITOR"))
                _ITEM.TX_ISSN = Dame_Texto(DR("TX_ISSN"))
                _ITEM.NU_ADQUISICION = Dame_Entero(DR("NU_ADQUISICION"))
                _ITEM.TX_ANO = Dame_Texto(DR("TX_ANO"))
                _ITEM.TX_VOLUMEN = Dame_Texto(DR("TX_VOLUMEN"))
                _ITEM.TX_PERIODO = Dame_Texto(DR("TX_PERIODO"))
                _ITEM.FE_ADQUISICION = Dame_Texto(DR("FE_ADQUISICION"))
                _ITEM.TX_PERIODICIDAD = Dame_Texto(DR("TX_PERIODICIDAD"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch EX As Exception
            Throw EX
        Finally
            pCerrarDR(CN, DR)
        End Try
    End Function
    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New()
        DATA = New DA_RPT_BOL_ANALITICO
    End Sub
End Class