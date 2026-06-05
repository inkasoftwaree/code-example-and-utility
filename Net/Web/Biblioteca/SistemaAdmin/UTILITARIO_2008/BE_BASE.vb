Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
Imports System.Web
Imports System.Drawing
Imports UTILITARIO.Funciones
<Serializable()> _
<DataContract()> _
Public Class BE_BASE
    Implements IDisposable

#Region " Atributos "
    Private ID_EST_REG_ As Integer
    Private FL_ENCONTRADO_ As Boolean

#End Region
#Region " Propiedades "

    Public Property FL_ENCONTRADO() As Boolean
        Get
            Return FL_ENCONTRADO_
        End Get
        Set(ByVal Value As Boolean)
            FL_ENCONTRADO_ = Value
        End Set
    End Property
    Public Property ID_EST_REG() As Integer
        Get
            Return ID_EST_REG_
        End Get
        Set(ByVal Value As Integer)
            ID_EST_REG_ = Value
        End Set
    End Property

#End Region

    Public Sub New()
        ID_EST_REG_ = 0
        FL_ENCONTRADO_ = False
    End Sub

    Public Sub Dispose() Implements System.IDisposable.Dispose
        Me.Dispose(True)
        System.GC.SuppressFinalize(Me)
    End Sub
    Private Sub Dispose(ByVal disposing As Boolean)
        If disposing = True Then
            ' If disposing equals true, dispose all managed 
            ' and unmanaged resources.

            ' Call the appropriate methods to clean up 
            ' unmanaged resources here.
            ' If disposing is false, 
            ' only the following code is executed.
        End If
    End Sub
    Public Sub pInicializa(ByVal FL_INICIALIZAR_ As Boolean)
        If FL_INICIALIZAR_ = True Then
            pInicializaVariables(Me)
        End If
    End Sub
End Class
