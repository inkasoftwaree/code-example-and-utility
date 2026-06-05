Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA, UTILITARIO
Imports System.Text
Imports System.IO

Public Class BL_RPT_BOL_MATERIAL
    Inherits BL_BASE
    Private DATA As DA_RPT_BOL_MATERIAL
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

    Public Function lst_para_boletin(ByVal BE_MATERIAL As BE_MATERIAL) As StringBuilder
        Dim I As Integer = 0
        Dim sb As New StringBuilder("")
        Try

            Dim fl_Material_Monografico As Boolean = False
            Dim fl_Material_Publicacion_Periodica As Boolean = False
            Dim fl_Material_Articulo As Boolean = False
            Dim _RESULTADO As List(Of BE_MATERIAL) = LST_MATERIAL_MONOGRAFICO(BE_MATERIAL)
            _RESULTADO.AddRange(LST_ARTICULO_PERIODISTICO(BE_MATERIAL))
            _RESULTADO.Sort(New Sorter(Of BE_MATERIAL)("ID_TIPO_MATERIAL, ID_MATERIAL DESC"))
            If _RESULTADO.Count > 0 Then
                For I = 0 To _RESULTADO.Count - 1
                    Dim _ITEM As BE_MATERIAL = _RESULTADO.Item(I)
                    If _ITEM.ID_TIPO_MATERIAL.Equals(1) And fl_Material_Monografico = False Then
                        sb.Append(Traslado("<h1>" & Traslado("Material Monográfico") & "</h1>"))
                        fl_Material_Monografico = True
                    ElseIf _ITEM.ID_TIPO_MATERIAL.Equals(2) And fl_Material_Articulo = False Then
                        sb.Append(Traslado("<h1>" & Traslado("Artículo Periodistico") & "</h1>"))
                        fl_Material_Articulo = True
                    ElseIf _ITEM.ID_TIPO_MATERIAL.Equals(3) And fl_Material_Publicacion_Periodica = False Then
                        sb.Append(Traslado("<h1>" & Traslado("Publicación Periodica") & "</h1>"))
                        fl_Material_Publicacion_Periodica = True
                    End If

                    If _ITEM.ID_TIPO_MATERIAL.Equals(1) Then
                        sb.Append(Material_Monografico(_ITEM))
                    ElseIf _ITEM.ID_TIPO_MATERIAL.Equals(2) Then
                        sb.Append(Articulo_Periodistico(_ITEM))
                    ElseIf _ITEM.ID_TIPO_MATERIAL.Equals(3) Then
                        sb.Append(Publicacion_Periodica(_ITEM))
                    End If

                    sb.Append("<br />")

                Next
            End If
            Return sb
        Catch ex As Exception
            Throw ex
        Finally
            data = Nothing
        End Try
    End Function

    Public Function Articulo_Periodistico(ByVal _ITEM As BE_MATERIAL) As String
        Dim sb As StringBuilder = New StringBuilder
        Dim tx_caratula As String = ""
        Try
            sb.Append("<table class='tbl'><tbody>")

            If Not Dame_Texto(_ITEM.TX_TITULO_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Titulo") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_TITULO_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_AUTOR_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Autor") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_AUTOR_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_FUENTE) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Fuente") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_FUENTE & ", Seccion : " & _ITEM.TX_SECCION & ", URL: " & _ITEM.TX_URL_FUENTE) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.TX_URL_FUENTE) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Dirección electronica: ") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_URL) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.FE_PUBLICACION) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Fecha publicación: ") & "</th>")
                sb.Append("<td>" & Traslado(Fecha(_ITEM.FE_PUBLICACION)) & "</td>")
                sb.Append("</tr>")
            End If

            If _ITEM.NU_PAGINA_INI > 0 Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Pagina: ") & "</th>")
                sb.Append("<td>" & "del " & _ITEM.NU_PAGINA_INI & " al " & _ITEM.NU_PAGINA_FIN & "</td>")
                sb.Append("</tr>")
            End If

            Dim TX_PIE As String = ""
            If Not Dame_Texto(_ITEM.PIE_TX_CIUDAD) Is Nothing Then
                TX_PIE = "Ciudad: " & _ITEM.PIE_TX_CIUDAD
            End If
            If Not Dame_Texto(_ITEM.PIE_TX_EDITORIAL) Is Nothing Then
                TX_PIE = TX_PIE & "&nbsp;&nbsp;&nbsp;Editorial: " & _ITEM.PIE_TX_EDITORIAL
            End If
            If Not Dame_Texto(_ITEM.PIE_TX_ANO) Is Nothing Then
                TX_PIE = TX_PIE & "&nbsp;&nbsp;&nbsp;Año: " & _ITEM.PIE_TX_ANO
            End If
            If Not Dame_Texto(TX_PIE) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>Pie&nbsp;Imprenta</th>")
                sb.Append("<td>" & Traslado(TX_PIE) & "</td>")
                sb.Append("</tr>")
            End If


            If Not Dame_Texto(_ITEM.TX_DESCRIPTOR) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Descriptores") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_DESCRIPTOR) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_RESUMEN) Is Nothing Then
                sb.Append("<tr>")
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

    Public Function Material_Monografico(ByVal _ITEM As BE_MATERIAL) As String
        Dim sb As StringBuilder = New StringBuilder
        Dim tx_caratula As String = ""
        Try
            sb.Append("<table class='tbl'><tbody>")

            If Not Dame_Texto(_ITEM.TX_SIGNATURA_MATERIAL) Is Nothing Then
                Dim TX_SIGNATURA As String = ""
                If _ITEM.SIG_FG_COLECC.Equals("1") Then
                    TX_SIGNATURA = TX_SIGNATURA & "  (Colección)"
                End If
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Signatura") & "</th><td>" & Traslado(TX_SIGNATURA & _ITEM.TX_SIGNATURA_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If


            If Not Dame_Texto(_ITEM.TX_TITULO_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Titulo") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_TITULO_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_AUTOR_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Autor") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_AUTOR_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If

            Dim TX_PIE As String = ""
            If Not Dame_Texto(_ITEM.PIE_TX_CIUDAD) Is Nothing Then
                TX_PIE = "Ciudad: " & _ITEM.PIE_TX_CIUDAD
            End If
            If Not Dame_Texto(_ITEM.PIE_TX_EDITORIAL) Is Nothing Then
                TX_PIE = TX_PIE & "&nbsp;&nbsp;&nbsp;Editorial: " & _ITEM.PIE_TX_EDITORIAL
            End If
            If Not Dame_Texto(_ITEM.PIE_TX_ANO) Is Nothing Then
                TX_PIE = TX_PIE & "&nbsp;&nbsp;&nbsp;Año: " & _ITEM.PIE_TX_ANO
            End If
            If Not Dame_Texto(TX_PIE) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>Pie&nbsp;Imprenta</th>")
                sb.Append("<td>" & Traslado(TX_PIE) & "</td>")
                sb.Append("</tr>")
            End If

            Dim tx_descripcion_fisica As String = ""
            If Not Dame_Texto(_ITEM.DES_TX_PAG) Is Nothing Then
                tx_descripcion_fisica = _ITEM.DES_TX_PAG & " páginas"
            End If
            If Not Dame_Texto(_ITEM.DES_TX_TOMO) Is Nothing Then
                tx_descripcion_fisica = tx_descripcion_fisica & "&nbsp;&nbsp;&nbsp;Tomo: " & _ITEM.DES_TX_TOMO
            End If
            If Not Dame_Texto(_ITEM.TX_TIPO_MEDIO) Is Nothing Then
                tx_descripcion_fisica = tx_descripcion_fisica & "&nbsp;&nbsp;&nbsp;Medio: " & _ITEM.TX_TIPO_MEDIO
            End If
            If Not Dame_Texto(_ITEM.TX_IDIOMA) Is Nothing Then
                tx_descripcion_fisica = tx_descripcion_fisica & "&nbsp;&nbsp;&nbsp;Idioma: " & _ITEM.TX_IDIOMA
            End If

            If Not Dame_Texto(tx_descripcion_fisica) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Descripción&nbsp;Física") & "</th>")
                sb.Append("<td>" & Traslado(tx_descripcion_fisica) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_EDICION) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Edición") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_EDICION) & "</td>")
                sb.Append("</tr>")
            End If

            Dim TX_COLECCCION As String = ""
            If Not Dame_Texto(_ITEM.SER_TX_NOM_COL) Is Nothing Then
                TX_COLECCCION = "Colección: " & Traslado(_ITEM.SER_TX_NOM_COL)
            End If
            If Not Dame_Texto(_ITEM.SER_TX_SUBSER) Is Nothing Then
                TX_COLECCCION = TX_COLECCCION & "   Subserie: " & _ITEM.SER_TX_SUBSER
            End If
            If Not Dame_Texto(TX_COLECCCION) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Serie") & "</th>")
                sb.Append("<td>" & Traslado(TX_COLECCCION) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_NOT_GEN) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Notas&nbsp;Generales") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_NOT_GEN) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_ISBN) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("ISBN") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_ISBN) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_ISSN) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("ISSN") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_ISSN) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_DESCRIPTOR) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Descriptores") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_DESCRIPTOR) & "</td>")
                sb.Append("</tr>")
            End If

            If Not Dame_Texto(_ITEM.TX_RESUMEN) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Resumen") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_RESUMEN) & "</td>")
                sb.Append("</tr>")
            End If

            If _ITEM.NU_ADQUISICION > 0 Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Adquisición") & "</th>")
                sb.Append("<td>" & Traslado(String.Concat(_ITEM.NU_ADQUISICION.ToString("000000"), ", fecha: ", Fecha(_ITEM.FE_ADQUISICION))) & "</td>")
                sb.Append("</tr>")
            End If


            'DESPUES VER SI SE PUEDE PONDER LA CARATULA
            'If dv("est_caratula").ToString = "A" And Todos_Los_Campos_ = True Then
            '    sb.Insert(30, "<td rowspan=""" & qt_filas & """ ><div style=""WIDTH: 140px; HEIGHT: 140px; TEXT-ALIGN: center;"" ><img src=""Controles/lst_image_caratula.aspx?id_material=" & dv("id_materi").ToString & """ /><div></td>")
            'End If

            sb.Append("</tbody></table>")
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Publicacion_Periodica(ByVal _ITEM As BE_MATERIAL) As String
        Dim sb As StringBuilder = New StringBuilder
        Try
            sb.Append("<table class=""tbl"" ><tbody>")
            If Not Dame_Texto(_ITEM.TX_TITULO_MATERIAL) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Titulo") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_TITULO_MATERIAL) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.PIE_TX_CIUDAD) Is Nothing Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Lugar") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.PIE_TX_CIUDAD) & "</td>")
                sb.Append("</tr>")
            End If
            If Not Dame_Texto(_ITEM.TX_PERIODICIDAD) Is Nothing Then
                sb.Append("<tr>")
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
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("ISSN") & "</th>")
                sb.Append("<td>" & Traslado(_ITEM.TX_ISSN) & "</td>")
                sb.Append("</tr>")
            End If
            If _ITEM.NU_ADQUISICION > 0 Then
                sb.Append("<tr>")
                sb.Append("<th>" & Traslado("Adquisición") & "</th>")
                sb.Append("<td>" & Traslado(String.Concat("N°  ", _ITEM.NU_ADQUISICION.ToString("000000"), "-", _ITEM.TX_ANO, ", Periodo: ", _ITEM.TX_PERIODO)) & "</td>")
                sb.Append("</tr>")
            End If
            sb.Append("</tbody></table>")
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST_MATERIAL_MONOGRAFICO(ByVal BE_MATERIAL As BE_MATERIAL) As List(Of BE_MATERIAL)
        Dim _RESULTADO As New List(Of BE_MATERIAL)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = DATA.LST_MATERIAL_MONOGRAFICO(cn, BE_MATERIAL)
            While dr.Read
                Dim _ITEM As New BE_MATERIAL
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.SIG_FG_COLECC = Dame_Texto(dr("SIG_FG_COLECC"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("TX_TITULO_MATERIAL"))
                _ITEM.TX_EDICION = Dame_Texto(dr("TX_EDICION"))
                _ITEM.DES_TX_TOMO = Dame_Texto(dr("DES_TX_TOMO"))
                _ITEM.PIE_TX_CIUDAD = Dame_Texto(dr("PIE_TX_CIUDAD"))
                _ITEM.SER_TX_NOM_COL = Dame_Texto(dr("SER_TX_NOM_COL"))
                _ITEM.TX_NOT_GEN = Dame_Texto(dr("TX_NOT_GEN"))
                _ITEM.SER_TX_SUBSER = Dame_Texto(dr("SER_TX_SUBSER"))
                _ITEM.TX_ISSN = Dame_Texto(dr("TX_ISSN"))
                _ITEM.TX_ISBN = Dame_Texto(dr("TX_ISBN"))
                _ITEM.TX_RESUMEN = Dame_Texto(dr("TX_RESUMEN"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR_MATERIAL"))
                _ITEM.DES_TX_PAG = Dame_Texto(dr("DES_TX_PAG"))
                _ITEM.PIE_TX_ANO = Dame_Texto(dr("PIE_TX_ANO"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("TX_AUTOR_MATERIAL"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(dr("TX_TIPO_MATERIAL"))
                _ITEM.TX_IDIOMA = Dame_Texto(dr("TX_IDIOMA"))
                _ITEM.TX_TIPO_MEDIO = Dame_Texto(dr("TX_TIPO_MEDIO"))
                _ITEM.TX_SIGNATURA_MATERIAL = Dame_Texto(dr("TX_SIGNATURA"))
                _ITEM.PUB_PERIODICA_TX_EDITOR = Dame_Texto(dr("PUB_PERIODICA_TX_EDITOR"))
                _ITEM.PIE_TX_EDITORIAL = Dame_Texto(dr("PIE_TX_EDITORIAL"))
                _ITEM.TX_PERIODICIDAD = Dame_Texto(dr("TX_PERIODICIDAD"))
                _ITEM.FE_PUBLICACION = Dame_Texto(dr("FE_PUBLICACION"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.NU_PAGINA_INI = Dame_Entero(dr("NU_PAGINA_INI"))
                _ITEM.NU_PAGINA_FIN = Dame_Entero(dr("NU_PAGINA_FIN"))
                _ITEM.NU_ADQUISICION = Dame_Entero(dr("NU_ADQUISICION"))
                _ITEM.FE_ADQUISICION = Dame_Texto(dr("FE_ADQUISICION"))
                _ITEM.TX_PERIODO = Dame_Texto(dr("TX_PERIODO"))
                _ITEM.TX_ANO = Dame_Texto(dr("TX_ANO"))
                _ITEM.TX_VOLUMEN = Dame_Texto(dr("TX_VOLUMEN"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function
    Public Function LST_ARTICULO_PERIODISTICO(ByVal BE_MATERIAL As BE_MATERIAL) As List(Of BE_MATERIAL)
        Dim _RESULTADO As New List(Of BE_MATERIAL)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = DATA.LST_ARTICULO_PERIODISTICO(cn, BE_MATERIAL)
            While dr.Read
                Dim _ITEM As New BE_MATERIAL
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("TX_TITULO_MATERIAL"))
                _ITEM.PIE_TX_CIUDAD = Dame_Texto(dr("PIE_TX_CIUDAD"))
                _ITEM.PIE_TX_ANO = Dame_Texto(dr("PIE_TX_ANO"))
                _ITEM.TX_RESUMEN = Dame_Texto(dr("TX_RESUMEN"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR_MATERIAL"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("TX_AUTOR_MATERIAL"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(dr("TX_TIPO_MATERIAL"))
                _ITEM.PIE_TX_EDITORIAL = Dame_Texto(dr("PIE_TX_EDITORIAL"))
                _ITEM.FE_PUBLICACION = Dame_Texto(dr("FE_PUBLICACION"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.NU_PAGINA_INI = Dame_Entero(dr("NU_PAGINA_INI"))
                _ITEM.NU_PAGINA_FIN = Dame_Entero(dr("NU_PAGINA_FIN"))
                _ITEM.TX_FUENTE = Dame_Texto(dr("TX_FUENTE"))
                _ITEM.TX_URL_FUENTE = Dame_Texto(dr("TX_URL_FUENTE"))
                _ITEM.TX_SECCION = Dame_Texto(dr("TX_SECCION"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function
    Public Overloads Sub Dispose()

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub


    Public Sub New()
        DATA = New DA_RPT_BOL_MATERIAL
    End Sub
End Class