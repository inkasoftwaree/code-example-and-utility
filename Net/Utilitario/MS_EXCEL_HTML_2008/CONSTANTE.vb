Option Explicit On 
Option Strict On
'HORIENTACION DE LA HOJA
Public Enum E_ORIENTACION
    Vertical = 0
    Horizontal
End Enum
Public Class CONSTANTE
    Inherits BASE
    'HORIENTACION DE LA HOJA   
    Private arr_orientacion_pagina__() As String = {"portrait", "landscape"}
    Public Function Orientacion_Hoja(ByVal Value As E_ORIENTACION) As String
        Return arr_orientacion_pagina__(Value)
    End Function


























    'Tipos de Criterio a utilizar en Criterio de Formato de ms Esxcel.
    Private tx_condicion_formato() As String = {"Between"}
    'Tipos de Datos para la Clase Data
    Private tx_tipo_dato() As String = {"general", "String", "Number"}

    Private tx_alineacion_vertical() As String = {"Ninguno", "Top", "Center", "Both", "Bottom"}

    Private tx_alineacion_horizontal() As String = {"Ninguno", "Left", "Center", "Right", "Both"}


    'Cuantos Twips son :
    Private Const QT_PUNTO_ As Double = 20
    Private Const QT_MILIMETRO_ As Double = 56.692913386
    Private Const QT_ANCHO_COLUMNA_TAB_TWIP_ As Integer = 720
    'fIN Cuantos Twips son :
    Public Function Tipo_Condicion_Formato(ByVal Value As E_TYPE_CONDITION) As String
        Return tx_condicion_formato(Value)
    End Function
    Public Function QT_ANCHO_COLUMNA_TAB_TWIP() As Integer
        Return QT_ANCHO_COLUMNA_TAB_TWIP_
    End Function

    Public Function Tipo_Objeto(ByVal value As E_DATA_TYPE) As String
        If value <> E_DATA_TYPE.NONE_ Then
            Return tx_tipo_dato(value)
        Else
            Return ""
        End If
    End Function

    Public Function QT_PUNTO() As Double
        Return QT_PUNTO_
    End Function

    Public Function QT_MILIMETRO() As Double
        Return QT_MILIMETRO_
    End Function

    Private tx_borde_() As String = {"none", "Continuous", "Dash", "Dot", "DashDot", "DashDotDot", "SlantDashDot", "Double"} 'Faltan Mas






    Public Function Alineacion_Vertical(ByVal Value As E_VERTICAL_ALIGNMENT) As String
        Return tx_alineacion_vertical(Value)
    End Function

    Public Function Alineacion_Horizontal(ByVal Value As E_HORIZONTAL_ALIGNMENT) As String
        Return tx_alineacion_horizontal(Value)
    End Function

    Public Function Border(ByVal Value As E_BORDE) As String
        Return tx_borde_(Value)
    End Function


    Public Sub New()
        'NU_TAMANO_LETRA_ = 10
    End Sub
End Class


Public Enum E_TAMANO_HOJA
    A4 = 0
End Enum
Public Enum E_HORIZONTAL_ALIGNMENT
    NONE = 0
    LEFT
    CENTER
    RIGTH
End Enum

Public Enum E_VERTICAL_ALIGNMENT
    NONE = 0
    TOP
    CENTER
    JUSTIFIED
    BOTTOM
End Enum

Public Enum E_BORDE
    NONE = 0
    Continuous
    Dash
    Dot
    DashDot
    DashDotDot
    SlantDashDot
    Double_
End Enum

Public Enum E_ESTILO_AJUSTE_IMAGEN
    EnLineaTexto = 0
    Cuadrado
    Estrecho
    DetrasDelTexto
    DelanteDelTexto
End Enum


Public Enum E_TYPE_JUMPS
    NONE
    PAGE
    LINE
End Enum

Public Enum E_TYPE_CONDITION
    BETWEEN
End Enum

Public Enum E_TYPE_PAGE_NUMBER
    NONE
    NUMBER
End Enum

Public Enum E_TAB_TYPE
    NONE
    NOT_FISRT_LINE_TABULATION
    TABULATION_ANY_PARAGRAPHS
End Enum
'"ninguno", "String", "Number", "DateTime"}
Public Enum E_DATA_TYPE
    NONE_
    STRING_
    NUMBER_
End Enum

Public Enum E_FORMULA_TYPE
    CONTAR_SI
    FRECUENCIA
End Enum
Public Interface I_Formula
    Function A_Texto() As String
End Interface
