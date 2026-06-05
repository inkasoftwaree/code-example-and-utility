Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
Imports JNE.UTILITARIO.Funciones
<Serializable()> _
<DataContract()> _
Public MustInherit Class BE_BASE
    Implements IDisposable
    Private ID_EST_REG_ As Integer
    Private TX_USU_CRE_ As String
    Private TX_USU_MOD_ As String
    Private TX_USU_ELI_ As String
    Private FL_ENCONTRADO_ As Boolean
    
    
    Public Property TX_USU_ELI() As String
        Get
            Return TX_USU_ELI_
        End Get
        Set(ByVal Value As String)
            TX_USU_ELI_ = Value
        End Set
    End Property
    
    Property FL_ENCONTRADO() As Boolean
        Get
            Return FL_ENCONTRADO_
        End Get
        Set(ByVal Value As Boolean)
            FL_ENCONTRADO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_EST_REG")> _
    Property ID_EST_REG() As Integer
        Get
            Return ID_EST_REG_
        End Get
        Set(ByVal Value As Integer)
            ID_EST_REG_ = Value
        End Set
    End Property
    Property TX_USU_MOD() As String
        Get
            Return TX_USU_MOD_
        End Get
        Set(ByVal Value As String)
            TX_USU_MOD_ = Value
        End Set
    End Property
    Property TX_USU_CRE() As String
        Get
            Return TX_USU_CRE_
        End Get
        Set(ByVal Value As String)
            TX_USU_CRE_ = Value
        End Set
    End Property
    
    Public Sub New()
        TX_USU_CRE_ = "ADMIN"
        TX_USU_ELI_ = "ADMIN"
        TX_USU_MOD_ = "ADMIN"
    End Sub
#Region " IDisposable Support "
    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes
    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                ' TODO: Liberar otro estado (objetos administrados).
            End If
            pDestruyeVariables(Me)
        End If
        Me.disposedValue = True
    End Sub
    ' Visual Basic agregó este código para implementar correctamente el modelo descartable.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region
    Public Sub pInicializa(ByVal FL_INICIALIZAR_ As Boolean)
        If FL_INICIALIZAR_ = True Then
            pInicializaVariables(Me)
        End If
    End Sub

End Class