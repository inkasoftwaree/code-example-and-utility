Option Explicit On
Imports System.Runtime.Serialization
Imports System.Reflection
Imports JNE.UTILITARIO.Funciones
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_PRESTAMO_DETALLE
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 16/05/2011
''' </history>
''' -----------------------------------------------------------------------------
''' Option Strict On

<Serializable()> _
<DataContract()> _
Public Class BE_PRESTAMO_DETALLE
    Inherits BE_BASE
#Region "Atributos"
    Private ID_ADQUISICION_PRESTADO_ As Integer
    Private FL_RENOVACION_ As Integer
#End Region
#Region "Propiedades"
    Public Property FL_RENOVACION() As Integer
        Get
            Return FL_RENOVACION_
        End Get
        Set(ByVal value As Integer)
            FL_RENOVACION_ = value
        End Set
    End Property


    Public Property ID_ADQUISICION_PRESTADO() As Integer
        Get
            Return ID_ADQUISICION_PRESTADO_
        End Get
        Set(ByVal value As Integer)
            ID_ADQUISICION_PRESTADO_ = value
        End Set
    End Property

#End Region
    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class