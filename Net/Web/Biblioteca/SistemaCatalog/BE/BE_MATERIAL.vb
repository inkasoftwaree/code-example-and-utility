Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports System.Runtime.Serialization
<Serializable()> _
<DataContract()> _
Public Class BE_MATERIAL
    Inherits BE_BASE
    Private SIG_TX_PREFIJ_ As String
    Private SIG_FG_COLECC_ As String
    Private SIG_TX_CLASIFICACION_ As String
    Private SIG_TX_NOT_INT_ As String
    Private SIG_TX_NUM_EDI_ As String
    Private SIG_TX_ANO_ As String

    Private DES_TX_TOMO_ As String
    Private DES_ID_TIPO_MEDIO_ As Integer
    Private DES_TX_PAG_ As String

    Private PIE_TX_ANO_ As String
    Private PIE_ID_EDITORIAL_ As Integer

    Private SER_TX_SUBSER_ As String
    Private SER_TX_NOM_COL_ As String

    Private TX_RESUME_ As String
    Private TX_EDICION_ As String
    Private TX_NOT_GEN_ As String

    Private TX_ISBN_ As String


    Private TX_FUENTE_ As String
    Private ID_PERIODO_ As Integer
    Private FE_PUBLIC_ As String
    Private PUB_PERIODICA_ID_EDITOR_ As Integer

    Private TX_TIPO_MEDIO_ As String
    Private TX_ADQUISICIONES_ As String

    Private ADQUISICIONES_ As List(Of BE.BE_ADQUISICION)

    Private FE_PUBLICACION_ As String

    Property FE_PUBLICACION() As String
        Get
            Return FE_PUBLICACION_
        End Get
        Set(ByVal Value As String)
            FE_PUBLICACION_ = Value
        End Set
    End Property

    Property TX_ADQUISICIONES() As String
        Get
            Return TX_ADQUISICIONES_
        End Get
        Set(ByVal Value As String)
            TX_ADQUISICIONES_ = Value
        End Set
    End Property
   

    Property PUB_PERIODICA_ID_EDITOR() As Integer
        Get
            Return PUB_PERIODICA_ID_EDITOR_
        End Get
        Set(ByVal Value As Integer)
            PUB_PERIODICA_ID_EDITOR_ = Value
        End Set
    End Property

    Property ADQUISICIONES() As List(Of BE.BE_ADQUISICION)
        Get
            Return ADQUISICIONES_
        End Get
        Set(ByVal Value As List(Of BE.BE_ADQUISICION))
            ADQUISICIONES_ = Value
        End Set
    End Property

#Region " Descripciones"


    Property TX_TIPO_MEDIO() As String
        Get
            Return TX_TIPO_MEDIO_
        End Get
        Set(ByVal Value As String)
            TX_TIPO_MEDIO_ = Value
        End Set
    End Property



#End Region

    Property SIG_FG_COLECC() As String
        Get
            Return SIG_FG_COLECC_
        End Get
        Set(ByVal Value As String)
            SIG_FG_COLECC_ = Value
        End Set
    End Property
    Property SIG_TX_CLASIFICACION() As String
        Get
            Return SIG_TX_CLASIFICACION_
        End Get
        Set(ByVal Value As String)
            SIG_TX_CLASIFICACION_ = Value
        End Set
    End Property
    Property SIG_TX_PREFIJO() As String
        Get
            Return SIG_TX_PREFIJ_
        End Get
        Set(ByVal Value As String)
            SIG_TX_PREFIJ_ = Value
        End Set
    End Property
    Property SIG_TX_NOT_INT() As String
        Get
            Return SIG_TX_NOT_INT_
        End Get
        Set(ByVal Value As String)
            SIG_TX_NOT_INT_ = Value
        End Set
    End Property
    Property SIG_TX_NUM_EDI() As String
        Get
            Return SIG_TX_NUM_EDI_
        End Get
        Set(ByVal Value As String)
            SIG_TX_NUM_EDI_ = Value
        End Set
    End Property
    Property SIG_TX_ANO() As String
        Get
            Return SIG_TX_ANO_
        End Get
        Set(ByVal Value As String)
            SIG_TX_ANO_ = Value
        End Set
    End Property
    Property TX_EDICION() As String
        Get
            Return TX_EDICION_
        End Get
        Set(ByVal Value As String)
            TX_EDICION_ = Value
        End Set
    End Property
    Property DES_TX_PAG() As String
        Get
            Return DES_TX_PAG_
        End Get
        Set(ByVal Value As String)
            DES_TX_PAG_ = Value
        End Set
    End Property
    Property DES_TX_TOMO() As String
        Get
            Return DES_TX_TOMO_
        End Get
        Set(ByVal Value As String)
            DES_TX_TOMO_ = Value
        End Set
    End Property
    Property DES_ID_TIPO_MEDIO() As Integer
        Get
            Return DES_ID_TIPO_MEDIO_
        End Get
        Set(ByVal Value As Integer)
            DES_ID_TIPO_MEDIO_ = Value
        End Set
    End Property
    Property PIE_ID_EDITORIAL() As Integer
        Get
            Return PIE_ID_EDITORIAL_
        End Get
        Set(ByVal Value As Integer)
            PIE_ID_EDITORIAL_ = Value
        End Set
    End Property
    Property PIE_TX_ANO() As String
        Get
            Return PIE_TX_ANO_
        End Get
        Set(ByVal Value As String)
            PIE_TX_ANO_ = Value
        End Set
    End Property
    Property SER_TX_NOM_COL() As String
        Get
            Return SER_TX_NOM_COL_
        End Get
        Set(ByVal Value As String)
            SER_TX_NOM_COL_ = Value
        End Set
    End Property
    Property TX_NOT_GEN() As String
        Get
            Return TX_NOT_GEN_
        End Get
        Set(ByVal Value As String)
            TX_NOT_GEN_ = Value
        End Set
    End Property
    Property SER_TX_SUBSER() As String
        Get
            Return SER_TX_SUBSER_
        End Get
        Set(ByVal Value As String)
            SER_TX_SUBSER_ = Value
        End Set
    End Property
    Property tx_isbn() As String
        Get
            Return TX_ISBN_
        End Get
        Set(ByVal Value As String)
            TX_ISBN_ = Value
        End Set
    End Property
    Property TX_FUENTE() As String
        Get
            Return TX_FUENTE_
        End Get
        Set(ByVal Value As String)
            TX_FUENTE_ = Value
        End Set
    End Property

    Private TX_URL_FUENTE_ As String
    Property TX_URL_FUENTE() As String
        Get
            Return TX_URL_FUENTE_
        End Get
        Set(ByVal Value As String)
            TX_URL_FUENTE_ = Value
        End Set
    End Property

    Private TX_SECCION_ As String
    Property TX_SECCION() As String
        Get
            Return TX_SECCION_
        End Get
        Set(ByVal Value As String)
            TX_SECCION_ = Value
        End Set
    End Property

    Property ID_PERIODO() As Integer
        Get
            Return ID_PERIODO_
        End Get
        Set(ByVal Value As Integer)
            ID_PERIODO_ = Value
        End Set
    End Property
    Property FE_PUBLIC() As String
        Get
            Return FE_PUBLIC_
        End Get
        Set(ByVal Value As String)
            FE_PUBLIC_ = Value
        End Set
    End Property
    Public Overloads Sub Dispose()
        ADQUISICIONES_.Clear()
        ADQUISICIONES_ = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub


    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
        ADQUISICIONES_ = New List(Of BE.BE_ADQUISICION)
    End Sub
End Class
