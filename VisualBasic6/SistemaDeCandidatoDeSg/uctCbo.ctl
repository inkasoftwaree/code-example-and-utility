VERSION 5.00
Begin VB.UserControl cCbo 
   BackStyle       =   0  'Transparent
   ClientHeight    =   510
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1950
   ScaleHeight     =   510
   ScaleWidth      =   1950
   Begin VB.ComboBox Cbo 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   75
      TabIndex        =   0
      Top             =   75
      Width           =   1815
   End
   Begin VB.Label lblID2 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Left            =   840
      TabIndex        =   3
      Top             =   1080
      Width           =   90
   End
   Begin VB.Label lblID1 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Left            =   600
      TabIndex        =   2
      Top             =   1080
      Width           =   90
   End
   Begin VB.Label LblID 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1950
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   75
      Width           =   105
   End
End
Attribute VB_Name = "cCbo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Ya As Boolean
Private objFunciones As ClsFunciones
Private Estado As Integer
Private Tecla As Boolean
Public Enum ECboTabla
       comboProceso = 1
       comboRegion = 2
       comboProvincia = 3
       comboDistrito = 4
End Enum
Event Click()
Private Sub LlenarRegistros(varConsulta As String)
   Dim objConexion As ClsConexion, Rs As ADODB.Recordset, i As Integer
   Set objConexion = New ClsConexion
 
 Set Rs = objConexion.Consulta(varConsulta)
   Cbo.Clear
   Cbo.AddItem "-Escojer-"
   Cbo.ItemData(Cbo.NewIndex) = 0
   
   If Rs.RecordCount <> 0 Then
      Rs.MoveFirst
      For i = 0 To Rs.RecordCount - 1
          Cbo.AddItem "" & Rs!Nombre
          Cbo.ItemData(Cbo.NewIndex) = "" & Rs!Codigo
          Rs.MoveNext
      Next i
   End If
   
   If Cbo.ListCount <= 0 Then
      Cbo.Enabled = False
     Else
      Cbo.ListIndex = 0
   End If
      
   

    
   Set objConexion = Nothing

End Sub


Private Sub Cbo_Change()

   If Ya = False Then Exit Sub
   Static YaEstoy As Boolean
    On Local Error Resume Next
    If Not YaEstoy Then
        YaEstoy = True
        objFunciones.unCombo_Change Cbo.Text, Cbo
        YaEstoy = False
    End If
    Err = 0
If Cbo.ListIndex <> -1 Then LblID.Caption = Cbo.ItemData(Cbo.ListIndex)


 
End Sub

Private Sub Cbo_Click()
  If Ya = False Then Exit Sub
  If Cbo.ListIndex = -1 Then Exit Sub
  LblID.Caption = Cbo.ItemData(Cbo.ListIndex)
  
  
  
End Sub

Private Sub Cbo_GotFocus()
   Call objFunciones.DespliegaComboBox(Cbo.hwnd)
End Sub

Private Sub Cbo_KeyDown(KeyCode As Integer, Shift As Integer)
  objFunciones.unCombo_KeyDown KeyCode
  If Cbo.ListIndex <> -1 Then LblID.Caption = Cbo.ItemData(Cbo.ListIndex)
End Sub

Private Sub Cbo_KeyPress(KeyAscii As Integer)
   objFunciones.unCombo_KeyPress KeyAscii
End Sub

Private Sub Cbo_LostFocus()
  objFunciones.unCombo_Change Cbo.Text, Cbo, True
End Sub




'Private Sub PAceptar()
'   If Val(Trim(LblID.Caption)) = 0 Then Exit Sub
'   TConsulta.Acepto = True
'   TConsulta.Codigo1 = Val(Trim(LblID.Caption))
'   TConsulta.Criterio = " " & Trim(Cbo.Text)
'   Unload Me
'   Set FrmBuscaTipo = Nothing
'End Sub



Private Sub Cbo_Validate(Cancel As Boolean)
If Trim(Cbo.Text) = "" Then

   LblID.Caption = 0
End If
End Sub

Private Sub LblID_Change()
    RaiseEvent Click
End Sub

Private Sub UserControl_Initialize()
Ya = False
  Tecla = True
 Set objFunciones = New ClsFunciones
 
   Ya = True
End Sub

Private Sub UserControl_Resize()
Cbo.Move 0, 0, UserControl.Width
End Sub

Private Sub UserControl_Terminate()
  Set objFunciones = Nothing
End Sub

Public Sub EjecutaConsulta(varTipo As ECboTabla)
    Dim varConsulta As String
    If varTipo = comboProceso Then
       varConsulta = "SELECT codigo, nombre FROM Proceso ORDER BY nombre"
     ElseIf varTipo = comboRegion Then
       varConsulta = "SELECT ubiregion AS codigo, region AS nombre FROM UbigeoDispensa " & _
                     "WHERE provincia IS NULL ORDER BY region"
     ElseIf varTipo = comboProvincia Then
       varConsulta = "SELECT ubiprovincia AS codigo, provincia AS nombre FROM UbigeoDispensa " & _
       "WHERE (distrito IS NULL) AND (ubiprovincia > 0) AND ubiregion = '?' ORDER BY provincia"
       varConsulta = objFunciones.Parametros(varConsulta, Val(lblID1.Caption))
     ElseIf varTipo = comboDistrito Then
       varConsulta = "SELECT ubidistrito AS codigo , distrito AS nombre FROM UbigeoDispensa " & _
       "WHERE (ubidistrito > 0) AND ubiregion = '?' AND ubiprovincia = '?' ORDER BY distrito"
       varConsulta = objFunciones.Parametros(varConsulta, Val(lblID1.Caption), Val(lblID2.Caption))
    End If


    Call LlenarRegistros(varConsulta)

End Sub

Public Property Get Codigo() As Integer
   Codigo = Val(LblID.Caption)
End Property
Public Property Let Codigo(ByVal vNewValue As Integer)
   LblID.Caption = vNewValue
End Property

Public Property Get Nombre() As String
   Nombre = Cbo.Text
End Property
Public Property Let Nombre(ByVal vNewValue As String)
    Cbo.Text = vNewValue
End Property

Public Property Get TamañoFuente() As Integer
Attribute TamañoFuente.VB_Description = "Tamaño de la letra"
Attribute TamañoFuente.VB_ProcData.VB_Invoke_Property = ";Apariencia"
Attribute TamañoFuente.VB_UserMemId = 0
  TamañoFuente = Cbo.Font.Size
End Property
  
Public Property Let TamañoFuente(ByVal vNewValue As Integer)
  Cbo.Font.Size = vNewValue
End Property

Public Property Get Enabled() As Boolean
    Enabled = Cbo.Enabled
End Property

Public Property Let Enabled(ByVal vNewValue As Boolean)
   Cbo.Enabled = vNewValue
End Property











Public Property Get ID1() As Double
   ID1 = Val(lblID1.Caption)
End Property
Public Property Let ID1(ByVal vNewValue As Double)
   lblID1.Caption = vNewValue
End Property

Public Property Get ID2() As Double
   ID2 = Val(lblID2.Caption)
End Property
Public Property Let ID2(ByVal vNewValue As Double)
   lblID2.Caption = vNewValue
End Property




Public Sub Borrar()
    LblID.Caption = 0
    Cbo.Clear
End Sub

Public Sub Ancho(varAncho As Long)
objFunciones.AnchoComboBox Cbo, varAncho
End Sub

Public Property Get ColorFondo() As Long
Attribute ColorFondo.VB_ProcData.VB_Invoke_Property = "StandardColor;Apariencia"
Attribute ColorFondo.VB_UserMemId = -501
   ColorFondo = Cbo.BackColor
End Property

Public Property Let ColorFondo(ByVal vNewValue As Long)
   Cbo.BackColor = vNewValue
End Property
