Option Explicit On 
Option Strict On
Imports System.Text
Public Class WORKSHEET
    Inherits BASE
    Private WORKSHEET_ As WORKSHEET
    Private NAME_ As String
    Private TABLE_ As TABLE
    Private NO_ORIENTACION_HOJA_ As E_ORIENTACION
    'Private NO_TAMANO_HOJA_ As E_TAMANO_HOJA
    Private QT_ESCALA_DE_IMPRESION_ As Integer
    Private Constante_ As CONSTANTE
    Private BLOCKED_ROWS_ As Integer
    Private FORMAT_CONDITIONAL_ As FORMAT_CONDITIONAL

    Private PRINT_AREA_ As String
    'R1C1:R11C7

    Public Sub PRINT_AREA(ByVal COLUMN_1 As Integer, ByVal ROW_1 As Integer, ByVal COLUMN_2 As Integer, ByVal ROW_2 As Integer)
        PRINT_AREA_ = "R" & ROW_1 & "C" & COLUMN_1 & ":" & "R" & ROW_2 & "C" & COLUMN_2
    End Sub


    Public ReadOnly Property NAME() As String
        Get
            Return NAME_
        End Get
    End Property

    Public Property BLOCKED_ROWS() As Integer
        Get
            Return BLOCKED_ROWS_
        End Get
        Set(ByVal value As Integer)
            BLOCKED_ROWS_ = value
        End Set
    End Property

    Public WriteOnly Property FORMAT_CONDITIONAL() As FORMAT_CONDITIONAL
        Set(ByVal value As FORMAT_CONDITIONAL)
            FORMAT_CONDITIONAL_ = value
        End Set
    End Property
    Public Property NO_ORIENTACION_HOJA() As E_ORIENTACION
        Get
            Return NO_ORIENTACION_HOJA_
        End Get
        Set(ByVal value As E_ORIENTACION)
            NO_ORIENTACION_HOJA_ = value
        End Set
    End Property

    Public Property QT_ESCALA_DE_IMPRESION() As Integer
        Get
            Return QT_ESCALA_DE_IMPRESION_
        End Get
        Set(ByVal value As Integer)
            QT_ESCALA_DE_IMPRESION_ = value
        End Set
    End Property


    Public WriteOnly Property TABLE() As TABLE
        Set(ByVal Value As TABLE)
            TABLE_ = Value
        End Set
    End Property



    Protected Friend Function A_Texto() As String
        Try
            Dim sb As New StringBuilder
            sb.Append("<Worksheet ss:Name='" & NAME_ & "'>" & Microsoft.VisualBasic.vbCrLf)

            sb.Append("<Names>" & Microsoft.VisualBasic.vbCrLf)

            If PRINT_AREA_ = "" Then
                PRINT_AREA_ = "R1C1:R30C15"
            End If

            sb.Append("<NamedRange ss:Name='Print_Area' ss:RefersTo='=" & NAME_ & "!" & PRINT_AREA_ & "'/>" & Microsoft.VisualBasic.vbCrLf) 'Luego Verificar

            sb.Append("</Names>" & Microsoft.VisualBasic.vbCrLf)

            If Not TABLE_ Is Nothing Then
                sb.Append(TABLE_.A_Texto)
            End If

            sb.Append("<WorksheetOptions xmlns='urn:schemas-microsoft-com:office:excel'>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<PageSetup>")
            If NO_ORIENTACION_HOJA_ <> E_ORIENTACION.Vertical Then
                sb.Append("<Layout x:Orientation='" & Constante_.Orientacion_Hoja(NO_ORIENTACION_HOJA_) & "'/>" & Microsoft.VisualBasic.vbCrLf)
            End If
            '<Header x:Margin="0"
            '		x:Data="&amp;ZENCAIZQUIERDO&amp;C&amp;&quot;Arial,Negrita&quot;&amp;11encCENTRO&amp;DENCADERECHO&#10;&amp;G"/>
            '<Footer x:Margin="0" x:Data="&amp;Z&amp;F&amp;C&amp;P DE &amp;#&amp;D&amp;H"/>
            '<PageMargins x:Bottom="0.78740157480314965" x:Left="0.78740157480314965"
            '		x:Right="0.78740157480314965" x:Top="0.78740157480314965"/>
            sb.Append("</PageSetup>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<NoSummaryColumnsRightDetail/>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<Print>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<ValidPrinterInfo/>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<PaperSizeIndex>9</PaperSizeIndex>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<HorizontalResolution>600</HorizontalResolution>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<VerticalResolution>600</VerticalResolution>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("</Print>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<Zoom>" & QT_ESCALA_DE_IMPRESION_ & "</Zoom>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<Selected/>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<FreezePanes/>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<FrozenNoSplit/>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<SplitHorizontal>" & BLOCKED_ROWS_ & "</SplitHorizontal>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<TopRowBottomPane>" & BLOCKED_ROWS_ & "</TopRowBottomPane>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<ActivePane>2</ActivePane>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("</WorksheetOptions>" & Microsoft.VisualBasic.vbCrLf)

            If Not FORMAT_CONDITIONAL_ Is Nothing Then
                sb.Append(FORMAT_CONDITIONAL_.A_Texto)
            End If

            sb.Append("</Worksheet>" & Microsoft.VisualBasic.vbCrLf)
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New(ByVal NAME__ As String, Optional ByVal BLOCKED_ROWS__ As Integer = 0)
        Constante_ = New CONSTANTE
        NAME_ = NAME__
        QT_ESCALA_DE_IMPRESION_ = 100
        BLOCKED_ROWS_ = BLOCKED_ROWS__
        PRINT_AREA_ = ""
    End Sub
End Class
