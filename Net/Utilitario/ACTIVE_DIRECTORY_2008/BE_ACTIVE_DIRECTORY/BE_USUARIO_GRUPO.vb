Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_USUARIO_GRUPO
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 16/06/2011
''' </history>
''' -----------------------------------------------------------------------------
Public Class BE_USUARIO_GRUPO
    Inherits BE_BASE
#Region "Atributos"
    Private TX_NAT_GUID_USUARIO_ As String
    Private TX_NAT_GUID_GRUPO_ As String
#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>PRIMARY KEY   </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NAT_GUID_USUARIO() As String
        Get
            Return TX_NAT_GUID_USUARIO_
        End Get
        Set(ByVal Value As String)
            TX_NAT_GUID_USUARIO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>PRIMARY KEY   </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NAT_GUID_GRUPO() As String
        Get
            Return TX_NAT_GUID_GRUPO_
        End Get
        Set(ByVal Value As String)
            TX_NAT_GUID_GRUPO_ = Value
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