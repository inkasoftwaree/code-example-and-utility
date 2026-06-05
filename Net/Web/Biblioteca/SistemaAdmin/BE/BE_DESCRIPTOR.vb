Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_DESCRIPTOR
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 15/01/2010
''' </history>
''' -----------------------------------------------------------------------------
<Serializable()> _
<DataContract()> _
Public Class BE_DESCRIPTOR
    Inherits BE_BASE
#Region "Atributos"

#End Region
#Region "Propiedades"


#End Region
    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
End Class