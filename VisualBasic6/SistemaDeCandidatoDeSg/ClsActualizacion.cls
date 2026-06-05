VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsAtualiza"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'Private WithEvents rsArray As ADODB.Recordset
Private Cmd As ADODB.Command

Private Sub Class_GetDataMember(DataMember As String, Data As Object)
    Set Data = rsArray
End Sub

Public Sub Init(a() As Double)

    Dim i As Long
    
    DataMembers.Add "Array Sample"
    
    Set rsArray = New ADODB.Recordset
    
    With rsArray
       .Fields.Append "Column1", adDouble
       .Fields.Append "Column2", adDouble
       .CursorType = adOpenStatic
       .LockType = adLockOptimistic
       .Open
        '//data
        For i = LBound(a) To UBound(a)
           .AddNew
           ![Column1] = a(i, 1)
           ![Column2] = a(i, 2)
           .Update
        Next
    End With
    
End Sub

