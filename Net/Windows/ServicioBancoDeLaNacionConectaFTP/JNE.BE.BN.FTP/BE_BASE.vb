Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
Imports System.ComponentModel
Imports JNE.UTILITARIO.Funciones
Public Class BE_BASE
    Implements IDisposable

    Private FL_SIT_REG_ As String
    Private ID_EST_REG_ As Integer
    Private FE_CRE_ As DateTime
    Private FE_MOD_ As DateTime
    Private FE_ELI_ As DateTime
    Private ID_USU_CRE_ As Integer
    Private ID_USU_MOD_ As Integer
    Private ID_USU_ELI_ As Integer

    Private FL_ENCONTRADO_ As Boolean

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
    Public Property FL_ENCONTRADO() As Boolean
        Get
            Return FL_ENCONTRADO_
        End Get
        Set(ByVal Value As Boolean)
            FL_ENCONTRADO_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	21/02/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FL_SIT_REG() As String
        Get
            Return FL_SIT_REG_
        End Get
        Set(ByVal Value As String)
            FL_SIT_REG_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	21/02/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_EST_REG() As Integer
        Get
            Return ID_EST_REG_
        End Get
        Set(ByVal Value As Integer)
            ID_EST_REG_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	21/02/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_CRE() As DateTime
        Get
            Return FE_CRE_
        End Get
        Set(ByVal Value As DateTime)
            FE_CRE_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	21/02/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_MOD() As DateTime
        Get
            Return FE_MOD_
        End Get
        Set(ByVal Value As DateTime)
            FE_MOD_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	21/02/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_ELI() As DateTime
        Get
            Return FE_ELI_
        End Get
        Set(ByVal Value As DateTime)
            FE_ELI_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	21/02/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_USU_CRE() As Integer
        Get
            Return ID_USU_CRE_
        End Get
        Set(ByVal Value As Integer)
            ID_USU_CRE_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	21/02/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_USU_MOD() As Integer
        Get
            Return ID_USU_MOD_
        End Get
        Set(ByVal Value As Integer)
            ID_USU_MOD_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	21/02/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_USU_ELI() As Integer
        Get
            Return ID_USU_ELI_
        End Get
        Set(ByVal Value As Integer)
            ID_USU_ELI_ = Value
        End Set
    End Property

    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes

    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                ' TODO: Liberar otro estado (objetos administrados).
            End If

            FL_SIT_REG_ = Nothing
            ID_EST_REG_ = Nothing
            FE_CRE_ = Nothing
            FE_MOD_ = Nothing
            FE_ELI_ = Nothing
            ID_USU_CRE_ = Nothing
            ID_USU_MOD_ = Nothing
            ID_USU_ELI_ = Nothing
            FL_ENCONTRADO_ = Nothing

            ' TODO: Liberar su propio estado (objetos no administrados).
            ' TODO: Establecer campos grandes como Null.
        End If
        Me.disposedValue = True
    End Sub

#Region " IDisposable Support "
    ' Visual Basic agregó este código para implementar correctamente el modelo descartable.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region

    Public Sub New()
        FL_ENCONTRADO_ = False
    End Sub
    Public Sub pInicializa(ByVal FL_INICIALIZAR_ As Boolean)
        If FL_INICIALIZAR_ = True Then
            pInicializaVariables(Me)
        End If
    End Sub
End Class
