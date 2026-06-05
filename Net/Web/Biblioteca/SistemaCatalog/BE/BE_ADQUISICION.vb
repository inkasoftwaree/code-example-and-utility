Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
<Serializable()> _
<DataContract()> _
Public Class BE_ADQUISICION
    Inherits BE_BASE
    Private ID_FORMA_INGRESO_ As Integer
    Private ID_TIPO_PRESTAMO_ As Integer
    Private TX_FORMA_INGRESO_ As String
    Private TX_OBSERVACION_ As String
    Private ID_SEGUIMIENTO_DETALLE_ As Integer
    Private ID_SEGUIMIENTO_ As Integer
    Private QT_ANALITICO_ As Integer
    Private QT_ADQUISICIONES_ As Integer

    Public Property QT_ADQUISICIONES() As Integer
        Get
            Return QT_ADQUISICIONES_
        End Get
        Set(ByVal Value As Integer)
            QT_ADQUISICIONES_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_TIPO_PRESTAMO")> _
    Property ID_TIPO_PRESTAMO() As Integer
        Get
            Return ID_TIPO_PRESTAMO_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_PRESTAMO_ = Value
        End Set
    End Property
    Property QT_ANALITICO() As Integer
        Get
            Return QT_ANALITICO_
        End Get
        Set(ByVal Value As Integer)
            QT_ANALITICO_ = Value
        End Set
    End Property

    Property TX_FORMA_INGRESO() As String
        Get
            Return TX_FORMA_INGRESO_
        End Get
        Set(ByVal Value As String)
            TX_FORMA_INGRESO_ = Value
        End Set
    End Property


    Property ID_SEGUIMIENTO() As Integer
        Get
            Return ID_SEGUIMIENTO_
        End Get
        Set(ByVal Value As Integer)
            ID_SEGUIMIENTO_ = Value
        End Set
    End Property
    Property ID_SEGUIMIENTO_DETALLE() As Integer
        Get
            Return ID_SEGUIMIENTO_DETALLE_
        End Get
        Set(ByVal Value As Integer)
            ID_SEGUIMIENTO_DETALLE_ = Value
        End Set
    End Property
    Property ID_FORMA_INGRESO() As Integer
        Get
            Return ID_FORMA_INGRESO_
        End Get
        Set(ByVal Value As Integer)
            ID_FORMA_INGRESO_ = Value
        End Set
    End Property
    Property TX_OBSERVACION() As String
        Get
            Return TX_OBSERVACION_
        End Get
        Set(ByVal Value As String)
            TX_OBSERVACION_ = Value
        End Set
    End Property

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
    Public Overloads Sub Dispose()

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

End Class