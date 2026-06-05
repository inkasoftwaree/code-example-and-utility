Option Explicit On 
Option Strict On
Imports System.Text
Public Class PARAGRAPH
    Inherits BASE
    Private ESTILO_PARRAFO_ As New PARAGRAPH_STYLE
    Private PALABRAS_ As New ArrayList
    Private IMAGEN_ As ArrayList
    Private QT_JUMPS_ As Integer
    Private TYPE_JUMPS_ As E_TYPE_JUMPS
    Private LINE_UP_ As Boolean
    Public WriteOnly Property LINE_UP() As Boolean
        Set(ByVal Value As Boolean)
            LINE_UP_ = Value
        End Set
    End Property

    Public Sub JUMPS(ByVal TYPE_JUMPS__ As E_TYPE_JUMPS, ByVal QT_JUMPS__ As Integer)
        TYPE_JUMPS_ = TYPE_JUMPS__
        QT_JUMPS_ = QT_JUMPS__
    End Sub
    Public WriteOnly Property PARAGRAPH_STYLE() As PARAGRAPH_STYLE
        Set(ByVal Value As PARAGRAPH_STYLE)
            ESTILO_PARRAFO_ = Value
        End Set
    End Property

    Public Sub ADD_IMAGE(ByVal IMAGEN__ As IMAGE)
        IMAGEN_.Add(IMAGEN__)
    End Sub
    Public Sub ADD_WORD(ByVal Palabra_ As WORD)
        PALABRAS_.Add(Palabra_)
    End Sub

    Public Sub New(ByVal ESTILO_PARRAFO__ As PARAGRAPH_STYLE, ByVal ParamArray Palabra_() As WORD)
        If ESTILO_PARRAFO__ Is Nothing Then
            ESTILO_PARRAFO_ = New PARAGRAPH_STYLE
        Else
            ESTILO_PARRAFO_ = ESTILO_PARRAFO__
        End If
        IMAGEN_ = New ArrayList
        For Each Pal As WORD In Palabra_
            PALABRAS_.Add(Pal)
        Next
    End Sub
    Public Sub New(ByVal ESTILO_PARRAFO__ As PARAGRAPH_STYLE)
        If ESTILO_PARRAFO__ Is Nothing Then
            ESTILO_PARRAFO_ = New PARAGRAPH_STYLE
        Else
            ESTILO_PARRAFO_ = ESTILO_PARRAFO__
        End If
        IMAGEN_ = New ArrayList
    End Sub
    Public Sub New()
        ESTILO_PARRAFO_ = New PARAGRAPH_STYLE
        IMAGEN_ = New ArrayList
        LINE_UP_ = False
    End Sub

    Public Sub New(ByVal ParamArray Palabra_() As WORD)
        ESTILO_PARRAFO_ = New PARAGRAPH_STYLE
        IMAGEN_ = New ArrayList
        For Each Pal As WORD In Palabra_
            PALABRAS_.Add(Pal)
        Next
        LINE_UP_ = False
    End Sub


    Protected Overrides Sub Finalize()
        MyBase.Finalize()
    End Sub

    Protected Friend Function A_Texto() As String
        Try
            Dim I As Integer = 0
            Dim sb As New StringBuilder
            If LINE_UP_ = True Then
                sb.Append("<w:p>")
                sb.Append("<w:r>")
                sb.Append("<w:pict>")
                sb.Append("<v:rect id='_x0000_i1025' style='width:0;height:1.5pt' o:hralign='center' o:hrstd='t' o:hr='t' fillcolor='#aca899' stroked='f'/>")
                sb.Append("</w:pict>")
                sb.Append("</w:r>")
                sb.Append("</w:p>")
            End If

            sb.Append("<w:p>" & Microsoft.VisualBasic.vbCrLf)
            If Not ESTILO_PARRAFO_ Is Nothing Then
                sb.Append(ESTILO_PARRAFO_.A_Texto)
            End If
            'Despues hacer los estilo de  la imagen
            For I = 0 To IMAGEN_.Count - 1
                Dim IM_ As IMAGE = CType(IMAGEN_(I), IMAGE)
                sb.Append(IM_.A_Texto)
                IM_.Dispose()
                IM_ = Nothing
            Next
            For I = 0 To PALABRAS_.Count - 1
                Dim Pal As WORD = CType(PALABRAS_(I), WORD)
                sb.Append(Pal.A_Texto)
            Next I
            sb.Append("</w:p>" & Microsoft.VisualBasic.vbCrLf)


            If TYPE_JUMPS_ = E_TYPE_JUMPS.LINE Then
                For I = 0 To QT_JUMPS_ - 1
                    'sb.Append("<w:cr />")
                    sb.Append("<w:p></w:p>")
                Next
            End If

            If TYPE_JUMPS_ = E_TYPE_JUMPS.PAGE Then
                sb.Append("<w:p><w:r><w:br w:type='page'/></w:r></w:p>")
            End If
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class