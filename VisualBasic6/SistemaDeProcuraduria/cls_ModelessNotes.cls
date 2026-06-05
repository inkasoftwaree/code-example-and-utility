VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsModal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements IVolatilModal
Private Acepta As Boolean
Private Texto As String
Private Titulo As String
Private Property Get IVolatilModal_Acepta() As Boolean
    IVolatilModal_Acepta = Acepta
End Property
Private Sub IVolatilModal_ShowDialog()
    Dim dlg As frmNotas
    Set dlg = New frmNotas
    With dlg
        .Texto = Texto
        .Titulo = Titulo
        Load dlg
        .Show vbModal
        Acepta = .Acepta
        If Acepta = True Then
            Texto = .Texto
        End If
    End With
    Unload dlg
End Sub
Private Property Get IVolatilModal_Texto() As String
    IVolatilModal_Texto = Texto
End Property
Private Property Let IVolatilModal_Texto(RHS As String)
    Texto = RHS
End Property
Private Property Let IVolatilModal_Titulo(RHS As String)
    Titulo = RHS
End Property
