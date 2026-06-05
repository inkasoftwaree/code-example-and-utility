VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IVolatilModal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'//CLASE : IVolatilModal
'//DESCRIPCIÓN : Interfaze que envuelve un formulario modal

Public Property Get Acepta() As Boolean
End Property

Public Property Let Titulo(strTexto As String)
End Property

Public Property Let Texto(strTexto As String)
End Property
Public Property Get Texto() As String
End Property

Public Sub ShowDialog()
End Sub
 

