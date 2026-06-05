Option Explicit On 
Option Strict On
Imports System.Text
Public Class IMAGE
    Inherits BASE

    Private NO_ESTILO_AJUSTE_ As E_ESTILO_AJUSTE_IMAGEN

    Private ALINEACION_HORIZONTAL_OBJETO_ As E_ALINEACION_HORIZONTAL_OBJETO


    Private TX_IMAGEN_ As String
    Private NO_IMAGEN_ As String
    Private QT_ANCHO_PT_ As Double
    Private QT_ALTO_PT_ As Double
    Private Constante_ As CONSTANTE


    Public WriteOnly Property ALINEACION_HORIZONTAL_OBJETO() As E_ALINEACION_HORIZONTAL_OBJETO
        Set(ByVal value As E_ALINEACION_HORIZONTAL_OBJETO)
            ALINEACION_HORIZONTAL_OBJETO_ = value
        End Set
    End Property

    Public WriteOnly Property QT_ANCHO_PT() As Double
        Set(ByVal value As Double)
            QT_ANCHO_PT_ = value
        End Set
    End Property
    Public WriteOnly Property QT_ALTO_PT() As Double
        Set(ByVal value As Double)
            QT_ALTO_PT_ = value
        End Set
    End Property


    Public WriteOnly Property NO_ESTILO_AJUSTE() As E_ESTILO_AJUSTE_IMAGEN
        Set(ByVal value As E_ESTILO_AJUSTE_IMAGEN)
            NO_ESTILO_AJUSTE_ = value
        End Set
    End Property

    Public WriteOnly Property TX_IMAGEN() As String
        Set(ByVal value As String)
            TX_IMAGEN_ = value
        End Set
    End Property

    Protected Friend Function A_Texto() As String
        Try
            If TX_IMAGEN_.Length > 0 Then
                Dim sb As New StringBuilder
                sb.Append("<w:r>")
                sb.Append("<w:pict>")
                sb.Append("<v:shapetype id='" & NO_IMAGEN_ & "' coordsize='21600,21600' o:spt='75' o:preferrelative='t' path='m@4@5l@4@11@9@11@9@5xe' filled='f' stroked='f'>")
                sb.Append("<v:stroke joinstyle='miter'/>")
                sb.Append("<v:formulas>")
                sb.Append("<v:f eqn='if lineDrawn pixelLineWidth 0'/>")
                sb.Append("<v:f eqn='sum @0 1 0'/>")
                sb.Append("<v:f eqn='sum 0 0 @1'/>")
                sb.Append("<v:f eqn='prod @2 1 2'/>")
                sb.Append("<v:f eqn='prod @3 21600 pixelWidth'/>")
                sb.Append("<v:f eqn='prod @3 21600 pixelHeight'/>")
                sb.Append("<v:f eqn='sum @0 0 1'/>")
                sb.Append("<v:f eqn='prod @6 1 2'/>")
                sb.Append("<v:f eqn='prod @7 21600 pixelWidth'/>")
                sb.Append("<v:f eqn='sum @8 21600 0'/>")
                sb.Append("<v:f eqn='prod @7 21600 pixelHeight'/>")
                sb.Append("<v:f eqn='sum @10 21600 0'/>")
                sb.Append("</v:formulas>")
                sb.Append("<v:path o:extrusionok='f' gradientshapeok='t' o:connecttype='rect'/>")
                sb.Append("<o:lock v:ext='edit' aspectratio='t'/>")
                sb.Append("</v:shapetype>")
                sb.Append("<w:binData w:name='wordml://" & NO_IMAGEN_ & ".jpg'>" & TX_IMAGEN_)
                sb.Append("</w:binData>")
                sb.Append("<v:shape id='_x0000_" & NO_IMAGEN_ & "' type='#" & NO_IMAGEN_ & "' style='position:absolute;left:0;margin-left:0;margin-top:0pt;width:" & QT_ANCHO_PT_ & "pt;height:" & QT_ALTO_PT_ & "pt;z-index:1;" & Constante_.Alineacion_Horizontal_Objeto(ALINEACION_HORIZONTAL_OBJETO_) & "'>")
                sb.Append("<v:imagedata src='wordml://" & NO_IMAGEN_ & ".jpg' o:title='1'/>")
                sb.Append("</v:shape>")
                sb.Append("</w:pict>")
                sb.Append("</w:r>")
                Return sb.ToString
            Else
                Return ""
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    Public Sub New(ByVal TX_IMAGEN__ As String, _
                   Optional ByVal QT_ANCHO_PT__ As Double = 75.45, _
                   Optional ByVal QT_ALTO_PT__ As Double = 75.45, Optional ByVal NO_IMAGEN__ As String = "UNICO")

        Constante_ = New CONSTANTE
        QT_ANCHO_PT_ = QT_ANCHO_PT__
        QT_ALTO_PT_ = QT_ALTO_PT__
        TX_IMAGEN_ = TX_IMAGEN__
        NO_IMAGEN_ = NO_IMAGEN__
    End Sub

    Protected Overrides Sub Finalize()
        Constante_.Dispose()
        Constante_ = Nothing
        MyBase.Finalize()
    End Sub
End Class
