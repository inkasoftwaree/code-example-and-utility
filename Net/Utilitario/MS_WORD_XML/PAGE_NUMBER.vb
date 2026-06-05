Option Explicit On 
Option Strict On
Imports System.Text
Imports System.Drawing
Public Class PAGE_NUMBER
    Inherits BASE
    Private ALINEACION_HORIZONTAL_ As E_HORIZONTAL_ALIGNMENT
    Private TYPE_PAGE_NUMBER_ As E_TYPE_PAGE_NUMBER
    Private Constante_ As CONSTANTE
    Private NOT_FIRST_SHEET_ As Boolean
    Public Property NOT_FIRST_SHEET() As Boolean
        Set(ByVal Value As Boolean)
            NOT_FIRST_SHEET_ = Value
        End Set
        Get
            Return NOT_FIRST_SHEET_
        End Get
    End Property

    Public WriteOnly Property TYPE_PAGE_NUMBER() As E_TYPE_PAGE_NUMBER
        Set(ByVal Value As E_TYPE_PAGE_NUMBER)
            TYPE_PAGE_NUMBER_ = Value
        End Set
    End Property
    Public WriteOnly Property HORIZONTAL_ALIGNMENT() As E_HORIZONTAL_ALIGNMENT
        Set(ByVal Value As E_HORIZONTAL_ALIGNMENT)
            ALINEACION_HORIZONTAL_ = Value
        End Set
    End Property
    Public Function A_Texto() As String
        Try

            Dim sb As New StringBuilder
            Dim I As Integer = 0

            sb.Append("<wx:pBdrGroup>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<wx:apo>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<wx:jc wx:val='" & Constante_.Alineacion_Horizontal(ALINEACION_HORIZONTAL_) & "'/>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("</wx:apo>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<w:p>")

            sb.Append("<w:pPr>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<w:pStyle w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.PiePaginaPredeterminado) & "' />" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<w:framePr w:wrap='around' w:vanchor='text' w:hanchor='margin' w:x-align='" & Constante_.Alineacion_Horizontal(ALINEACION_HORIZONTAL_) & "' w:y='1'/>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<w:rPr><w:rStyle w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.PiePaginaPredeterminado) & "'/></w:rPr>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("</w:pPr>" & Microsoft.VisualBasic.vbCrLf)

            'sb.Append("<w:rPr><w:rStyle w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.PiePaginaPredeterminado) & "'/></w:rPr>")

            sb.Append("<w:r><w:rPr><w:rStyle w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.PiePaginaPredeterminado) & "'/></w:rPr><w:fldChar w:fldCharType='begin'/></w:r>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<w:r><w:rPr><w:rStyle w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.PiePaginaPredeterminado) & "'/></w:rPr><w:instrText>PAGE  </w:instrText></w:r>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<w:r><w:rPr><w:rStyle w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.PiePaginaPredeterminado) & "'/></w:rPr><w:fldChar w:fldCharType='end'/></w:r>" & Microsoft.VisualBasic.vbCrLf)


            sb.Append("</w:p>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("</wx:pBdrGroup>" & Microsoft.VisualBasic.vbCrLf)

            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New(Optional ByVal ALINEACION_HORIZONTAL__ As E_HORIZONTAL_ALIGNMENT = E_HORIZONTAL_ALIGNMENT.RIGTH, Optional ByVal NOT_FIRST_SHEET__ As Boolean = False)
        Constante_ = New CONSTANTE
        ALINEACION_HORIZONTAL_ = ALINEACION_HORIZONTAL__
        NOT_FIRST_SHEET_ = NOT_FIRST_SHEET__
    End Sub
End Class
