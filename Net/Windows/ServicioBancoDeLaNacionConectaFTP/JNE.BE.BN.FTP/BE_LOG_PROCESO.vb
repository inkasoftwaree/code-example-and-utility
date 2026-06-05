Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : JNE.BN.FTP.BE
''' Class	 : BE_LOG_PROCESO
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 09/01/2009
''' </history>
''' -----------------------------------------------------------------------------
Public Class BE_LOG_PROCESO
    Inherits BE_BASE
#Region "Atributos"
    Private ID_PROCESO_ As Integer
    Private FG_ETAPA_ As String
    Private FG_ERROR_ As String
#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_PROCESO() As Integer
        Get
            Return ID_PROCESO_
        End Get
        Set(ByVal Value As Integer)
            ID_PROCESO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FG_ETAPA() As String
        Get
            Return FG_ETAPA_
        End Get
        Set(ByVal Value As String)
            FG_ETAPA_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FG_ERROR() As String
        Get
            Return FG_ERROR_
        End Get
        Set(ByVal Value As String)
            FG_ERROR_ = Value
        End Set
    End Property
#End Region

    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
End Class