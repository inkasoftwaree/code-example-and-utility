Option Explicit On 
Option Strict On
Public Class CONSTANTE
    Inherits BASE

    Private tx_alineacion_vertical_objeto() As String = {"ninguno", "absolute", "top", "center", "bottom", "inside", "outside"}
    Private tx_alineacion_horizontal_objeto() As String = {"ninguno", "absolute", "left", "center", "right", "inside", "outside"}

    Private tx_alineacion_horizontal_relativo_objeto() As String = {"ninguno", "margin", "page", "text", "char"}
    Private tx_alineacion_vertical_relativo_objeto() As String = {"ninguno", "margin", "page", "text", "line"}

    Private tx_alineacion_vertical() As String = {"Ninguno", "top", "center", "both", "bottom"}
    Private tx_alineacion_horizontal() As String = {"left", "left", "center", "right", "both", "medium-kashida", "distribute", "list-tab", "# high-kashida", "low-kashida", "thai-distribute"}
    'Private NU_TAMANO_LETRA_ As Integer

    'Cuantos Twips son :
    Private Const QT_PUNTO_ As Double = 20
    Private Const QT_MILIMETRO_ As Double = 56.692913386
    Private Const QT_ANCHO_COLUMNA_TAB_TWIP_ As Integer = 720
    'fIN Cuantos Twips son :

    Public Function QT_ANCHO_COLUMNA_TAB_TWIP() As Integer
        Return QT_ANCHO_COLUMNA_TAB_TWIP_
    End Function

    Public Function Alineacion_Vertical_Relativo_Objeto(ByVal value As E_ALINEACION_VERTICAL_RELATIVO_OBJETO) As String
        If value <> E_ALINEACION_VERTICAL_RELATIVO_OBJETO.none Then
            Return "mso-position-vertical-relative:" & tx_alineacion_vertical_relativo_objeto(value) & ";"
        Else
            Return ""
        End If
    End Function

    Public Function Alineacion_Horizontal_Relativo_Objeto(ByVal value As E_ALINEACION_HORIZONTAL_RELATIVO_OBJETO) As String
        If value <> E_ALINEACION_HORIZONTAL_RELATIVO_OBJETO.none Then
            Return "mso-position-horizontal-relative:" & tx_alineacion_horizontal_relativo_objeto(value) & ";"
        Else
            Return ""
        End If
    End Function

    Public Function Alineacion_Vertical_Objeto(ByVal value As E_ALINEACION_VERTICAL_OBJETO) As String
        If value <> E_ALINEACION_VERTICAL_OBJETO.none Then
            Return "mso-position-vertical:" & tx_alineacion_vertical_objeto(value) & ";"
        Else
            Return ""
        End If
    End Function

    Public Function Alineacion_Horizontal_Objeto(ByVal value As E_ALINEACION_HORIZONTAL_OBJETO) As String
        If value <> E_ALINEACION_HORIZONTAL_OBJETO.none Then
            Return "mso-position-horizontal:" & tx_alineacion_horizontal_objeto(value) & ";"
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


    Private tx_borde_() As String = {"none", "nil", "single", "thick", "double", "dotted", "dashed", "dot-dash", "dot-dot-dash", "triple", "thin-thick-small-gap", "thick-thin-small-gap", "thin-thick-thin-small-gap", "thin-thick-medium-gap", "thick-thin-medium-gap", "thin-thick-thin-medium-gap"} 'Faltan Mas

    Private tx_orientacion_pagina__() As String = {"portrait", "landscape"}

    Private tx_estilo_predeterminado_() As String = {"ParrafoPredeterminado", "CaracterPredeterminado", "ListaPredeterminado", "EncabezadoPredeterminado", "PiePaginaPredeterminado", "TablaPredeterminado"}

    Public Function Estilo_Predeterminado(ByVal Value As E_ESTILO_PREDETERMINADO) As String
        Return tx_estilo_predeterminado_(Value)
    End Function

    Public Function Orientacion_Hoja(ByVal Value As E_ORIENTACION) As String
        Return tx_orientacion_pagina__(Value)
    End Function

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
Public Enum E_ORIENTACION
    Vertical = 0
    Horizontal
End Enum

Public Enum E_TAMANO_HOJA
    A4 = 0
End Enum
Public Enum E_HORIZONTAL_ALIGNMENT
    NONE = 0
    LEFT
    CENTER
    RIGTH
    JUSTIFIED
    MediumKashida
    Distribute
    ListTab
    HighKashida
    LowKashida
    ThaiDistribute
End Enum

Public Enum E_VERTICAL_ALIGNMENT
    NONE = 0
    TOP
    CENTER
    JUSTIFIED
    BOTTOM
End Enum

Public Enum E_BORDE
    none = 0
    Nil
    Simple
    Thick
    doble
    dotted
    dashed
    DotDash
    DotDotDash
    Triple
    ThinThickSmallGap
    ThickThinSmallGap
    ThinThickThinSmallGap
    ThinThickMediumGap
    ThickThinMediumGap
    ThinThickThinMediumGap
End Enum

Public Enum E_ESTILO_AJUSTE_IMAGEN
    EnLineaTexto = 0
    Cuadrado
    Estrecho
    DetrasDelTexto
    DelanteDelTexto
End Enum


Public Enum E_ALINEACION_VERTICAL_OBJETO
    none
    Absoluto
    Arriba
    Centrado
    Abajo
    Inside
    Outside
End Enum

Public Enum E_ALINEACION_HORIZONTAL_OBJETO
    none
    Absoluto
    Izquierdo
    Centrado
    Derecho
    Inside
    Outside
End Enum

Public Enum E_ALINEACION_VERTICAL_RELATIVO_OBJETO
    none
    MARGEN
    PAGINA
    TEXTO
    CARACTER
End Enum

Public Enum E_TYPE_JUMPS
    NONE
    PAGE
    LINE
End Enum

Public Enum E_ALINEACION_HORIZONTAL_RELATIVO_OBJETO
    none
    MARGEN
    PAGINA
    TEXTO
    LINEA
End Enum

Public Enum E_ESTILO_PREDETERMINADO
    ParrafoPredeterminado
    CaracterPredeterminado
    ListaPredeterminado
    EncabezadoPredeterminado
    PiePaginaPredeterminado
    TablaPredeterminado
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