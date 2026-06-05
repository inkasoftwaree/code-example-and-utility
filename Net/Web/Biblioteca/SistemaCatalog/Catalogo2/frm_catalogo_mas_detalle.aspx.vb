Option Strict On
Option Explicit On 
Imports System.IO
Imports System.Text
Imports JNE.UTILITARIO.Funciones
Partial Class frm_catalogo_mas_detalle
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load

        Me.div_material.InnerHtml = fMaterial(Dame_Entero(Request("ID_TIPO_MATERIAL")), _
                                    Dame_Entero(Request("ID_MATERIAL")), _
                                    Dame_Entero(Request("ID_ANALITICO")))

        imgCARATULA_.Src = "hdlCaratula.ashx?ID_MATERIAL=" & Dame_Texto(Request("ID_MATERIAL"))
        pAgregarVisita(9)
    End Sub

    Private Function fMaterial(ByVal ID_TIPO_MATERIAL_ As Integer, ByVal ID_MATERIAL_ As Integer, ByVal ID_ANALITICO_ As Integer) As String
        Dim BL_RPT_BOL_MATERIAL As New BL.BL_RPT_BOL_MATERIAL
        Dim BL_RPT_BOL_ANALITICO As New BL.BL_RPT_BOL_ANALITICO
        Dim sb As StringBuilder = New StringBuilder
        Try
            If ID_TIPO_MATERIAL_ = 1 Then
                sb.Append(BL_RPT_BOL_MATERIAL.Material_Monografico(ID_MATERIAL_))
            ElseIf ID_TIPO_MATERIAL_ = 2 Then
                sb.Append(BL_RPT_BOL_MATERIAL.Articulo_Periodistico(ID_MATERIAL_))
            ElseIf ID_TIPO_MATERIAL_ = 3 Then
                sb.Append(BL_RPT_BOL_MATERIAL.Publicacion_Periodica(ID_MATERIAL_))
            ElseIf ID_TIPO_MATERIAL_ = 4 Then
                sb.Append(BL_RPT_BOL_ANALITICO.Analisis_Monografico(ID_ANALITICO_))
            ElseIf ID_TIPO_MATERIAL_ = 5 Then
                sb.Append(BL_RPT_BOL_ANALITICO.Analisis_Publicacion_Periodica(ID_ANALITICO_))
            End If
            Return sb.ToString
        Catch ex As Exception
            Return "Error"
        Finally
            BL_RPT_BOL_MATERIAL.Dispose()
            BL_RPT_BOL_MATERIAL = Nothing
            BL_RPT_BOL_ANALITICO.Dispose()
            BL_RPT_BOL_ANALITICO = Nothing
        End Try
    End Function


End Class

