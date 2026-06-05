Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
<Serializable()> _
<DataContract()> _
Public Class BE_TIPO
    Inherits BE_BASE
    Private ID_TIPO_ As Integer
    Private ID_GRUPO_ As Integer
    Private TX_GRUPO_ As String
    Private TX_TIPO_ As String
    Private TX_SIGLA_ As String
    Private FL_DEFAULT_ As String
    Public Property FL_DEFAULT() As String
        Get
            Return FL_DEFAULT_
        End Get
        Set(ByVal Value As String)
            FL_DEFAULT_ = Value
        End Set
    End Property
    Public Property TX_GRUPO() As String
        Get
            Return TX_GRUPO_
        End Get
        Set(ByVal Value As String)
            TX_GRUPO_ = Value
        End Set
    End Property
    Public Property TX_SIGLA() As String
        Get
            Return TX_SIGLA_
        End Get
        Set(ByVal Value As String)
            TX_SIGLA_ = Value
        End Set
    End Property

    Public Property ID_GRUPO() As Integer
        Get
            Return ID_GRUPO_
        End Get
        Set(ByVal Value As Integer)
            ID_GRUPO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_TIPO")> _
    Public Property ID_TIPO() As Integer
        Get
            Return ID_TIPO_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_TIPO")> _
    Public Property TX_TIPO() As String
        Get
            Return TX_TIPO_
        End Get
        Set(ByVal Value As String)
            TX_TIPO_ = Value
        End Set
    End Property

    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
End Class
Partial Public Class BE_TIPO
    Dim OOOO_ As String
    Public Property OOOO() As String
        Get
            Return OOOO_
        End Get
        Set(ByVal value As String)
            OOOO_ = value
        End Set
    End Property
End Class

