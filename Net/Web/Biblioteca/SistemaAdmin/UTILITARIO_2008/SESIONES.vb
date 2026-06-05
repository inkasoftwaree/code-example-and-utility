Option Strict On
Option Explicit On
Imports System.Runtime.Serialization

<Serializable()> _
<DataContract()> _
  Public Class BE_SESSION_SISVER
    Private ID_ENTE_ As Integer
    Private TX_USUARIO_ As String
    Private TX_NOMBRES_USUARIO_ As String
    <DataMember(EmitDefaultValue:=False, Name:="ID_ENTE")> _
  Public Property ID_ENTE() As Integer
        Get
            Return ID_ENTE_
        End Get
        Set(ByVal Value As Integer)
            ID_ENTE_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_USUARIO")> _
  Public Property TX_USUARIO() As String
        Get
            Return TX_USUARIO_
        End Get
        Set(ByVal Value As String)
            TX_USUARIO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_NOMBRES_USUARIO")> _
    Public Property TX_NOMBRES_USUARIO() As String
        Get
            Return TX_NOMBRES_USUARIO_
        End Get
        Set(ByVal Value As String)
            TX_NOMBRES_USUARIO_ = Value
        End Set
    End Property
End Class