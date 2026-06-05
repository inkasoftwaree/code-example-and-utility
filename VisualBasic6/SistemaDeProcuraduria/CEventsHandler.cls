VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CEventsHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event RaisedEvent(Sender As Object, EventName As String, EventArgs As Variant)

Public Sub Trigger(Sender As Object, EventName As String, EventArgs As Variant)
    
     RaiseEvent RaisedEvent(Sender, EventName, EventArgs)
    
End Sub




