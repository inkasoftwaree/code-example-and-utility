Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : JNE.BN.FTP.BE
''' Class	 : BE_PROCESO
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' Archivos cargados en la Base de datos
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 09/01/2009
''' </history>
''' -----------------------------------------------------------------------------
Public Class BE_PROCESO
    Inherits BE_BAse
#Region "Atributos"
    Private ID_PROCESO_ As Integer
    Private TX_FECHA_PROCESO_ As String
    Private TX_HORA_PROCESO_ As String
    Private TX_FECHA_ARCHIVO_ As String
    Private qt_registro_cal_ As Integer
    Private TX_NOMBRE_ARCHIVO_ As String
    Private QT_REGISTRO_ As Integer
    Private SS_TOTAL_ As Decimal
    Private SS_TOTAL_CAL_ As Decimal
    Private FL_MES_DIFERENTE_ As Boolean

    Private FL_ARCHIVO_SIN_REGISTROS_ As Boolean

#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Archivos sin registros
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FL_ARCHIVO_SIN_REGISTROS() As Boolean
        Get
            Return FL_ARCHIVO_SIN_REGISTROS_
        End Get
        Set(ByVal Value As Boolean)
            FL_ARCHIVO_SIN_REGISTROS_ = Value
        End Set
    End Property
    Public ReadOnly Property TX_ANO() As String
        Get
            Return TX_FECHA_PROCESO_.Substring(0, 4)
        End Get
    End Property
    Public ReadOnly Property TX_MES() As String
        Get
            Return TX_FECHA_PROCESO_.Substring(4, 2)
        End Get
    End Property
    Public ReadOnly Property TX_DIA() As String
        Get
            Return TX_FECHA_PROCESO_.Substring(6, 2)
        End Get
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Mes Diferente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FL_MES_DIFERENTE() As Boolean
        Get
            Return FL_MES_DIFERENTE_
        End Get
        Set(ByVal Value As Boolean)
            FL_MES_DIFERENTE_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Cantidad de registros del archivo que se calcula
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property QT_REGISTRO_CAL() As Integer
        Get
            Return qt_registro_cal_
        End Get
        Set(ByVal Value As Integer)
            qt_registro_cal_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Cantidad de registros del archivo de texto
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property QT_REGISTRO() As Integer
        Get
            Return QT_REGISTRO_
        End Get
        Set(ByVal Value As Integer)
            QT_REGISTRO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Total de dinero del archivo de texto calculado
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property SS_TOTAL_CAL() As Decimal
        Get
            Return SS_TOTAL_CAL_
        End Get
        Set(ByVal Value As Decimal)
            SS_TOTAL_CAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Total de dinero del archivo de texto
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property SS_TOTAL() As Decimal
        Get
            Return SS_TOTAL_
        End Get
        Set(ByVal Value As Decimal)
            SS_TOTAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Codigo del proceso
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
    ''' Fecha de cargar del archivo
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_FECHA_PROCESO() As String
        Get
            Return TX_FECHA_PROCESO_
        End Get
        Set(ByVal Value As String)
            TX_FECHA_PROCESO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Hora de carga del archivo
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_HORA_PROCESO() As String
        Get
            Return TX_HORA_PROCESO_
        End Get
        Set(ByVal Value As String)
            TX_HORA_PROCESO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Fecha del archivo
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_FECHA_ARCHIVO() As String
        Get
            Return TX_FECHA_ARCHIVO_
        End Get
        Set(ByVal Value As String)
            TX_FECHA_ARCHIVO_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Nombre del archivo
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	09/01/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NOMBRE_ARCHIVO() As String
        Get
            Return TX_NOMBRE_ARCHIVO_
        End Get
        Set(ByVal Value As String)
            TX_NOMBRE_ARCHIVO_ = Value
        End Set
    End Property
#End Region

    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
        FL_MES_DIFERENTE_ = False
        FL_ARCHIVO_SIN_REGISTROS_ = True
    End Sub
End Class