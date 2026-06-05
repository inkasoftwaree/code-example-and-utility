Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : JNE.BN.FTP.BE
''' Class	 : BE_CONFIGUACION
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' Configuraciones de FTP
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 08/01/2009
''' </history>
''' -----------------------------------------------------------------------------
Public Class BE_CONFIGURACION
    Inherits BE_BASE
#Region "Atributos"
    Private NO_CONFIGURACION_ As String
    Private NO_HOST_ As String
    Private NO_PUERTO_ As String
    Private NO_USUARIO_ As String
    Private NO_CLAVE_ As String
    Private CO_CONFIGURACION_ As Integer
#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Nombre de la Configuracion
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	08/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NO_CONFIGURACION() As String
        Get
            Return NO_CONFIGURACION_
        End Get
        Set(ByVal Value As String)
            NO_CONFIGURACION_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Host del FTP
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	08/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NO_HOST() As String
        Get
            Return NO_HOST_
        End Get
        Set(ByVal Value As String)
            NO_HOST_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Puerto
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	08/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NO_PUERTO() As String
        Get
            Return NO_PUERTO_
        End Get
        Set(ByVal Value As String)
            NO_PUERTO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Nombre de usuario del FTP
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	08/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NO_USUARIO() As String
        Get
            Return NO_USUARIO_
        End Get
        Set(ByVal Value As String)
            NO_USUARIO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Clave del FTP
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	08/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NO_CLAVE() As String
        Get
            Return NO_CLAVE_
        End Get
        Set(ByVal Value As String)
            NO_CLAVE_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	08/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property CO_CONFIGURACION() As Integer
        Get
            Return CO_CONFIGURACION_
        End Get
        Set(ByVal Value As Integer)
            CO_CONFIGURACION_ = Value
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