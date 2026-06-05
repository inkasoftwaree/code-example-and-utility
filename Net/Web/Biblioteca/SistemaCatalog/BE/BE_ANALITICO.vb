Option Strict On
Option Explicit On
Imports System.Collections.Generic
Public Class BE_ANALITICO
    Inherits BE_BASE

    Private NU_PAGINA_INI_ As Integer
    Private NU_PAGINA_FIN_ As Integer

    Private MATERIAL_ As BE.BE_MATERIAL
    Private ADQUISICION_ As BE.BE_ADQUISICION



    Property MATERIAL() As BE.BE_MATERIAL
        Get
            Return MATERIAL_
        End Get
        Set(ByVal Value As BE.BE_MATERIAL)
            MATERIAL_ = Value
        End Set
    End Property

    Property ADQUISICION() As BE.BE_ADQUISICION
        Get
            Return ADQUISICION_
        End Get
        Set(ByVal Value As BE.BE_ADQUISICION)
            ADQUISICION_ = Value
        End Set
    End Property



    Property NU_PAGINA_INI() As Integer
        Get
            Return NU_PAGINA_INI_
        End Get
        Set(ByVal Value As Integer)
            NU_PAGINA_INI_ = Value
        End Set
    End Property
    Property NU_PAGINA_FIN() As Integer
        Get
            Return NU_PAGINA_FIN_
        End Get
        Set(ByVal Value As Integer)
            NU_PAGINA_FIN_ = Value
        End Set
    End Property

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)


        MATERIAL_ = New BE.BE_MATERIAL(FL_INICIALIZAR_)
        ADQUISICION_ = New BE.BE_ADQUISICION(FL_INICIALIZAR_)
    End Sub

    Public Overloads Sub Dispose()
        MATERIAL_.Dispose()
        MATERIAL_ = Nothing
        ADQUISICION_.Dispose()
        ADQUISICION_ = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class