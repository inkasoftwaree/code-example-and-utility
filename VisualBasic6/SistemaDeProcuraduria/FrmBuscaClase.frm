VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmEscojer 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000004&
   ClientHeight    =   1080
   ClientLeft      =   3570
   ClientTop       =   6615
   ClientWidth     =   7155
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   Icon            =   "FrmBuscaClase.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   Moveable        =   0   'False
   PaletteMode     =   2  'Custom
   ScaleHeight     =   1080
   ScaleWidth      =   7155
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Cbo 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      IntegralHeight  =   0   'False
      ItemData        =   "FrmBuscaClase.frx":0CCA
      Left            =   150
      List            =   "FrmBuscaClase.frx":0CCC
      TabIndex        =   0
      Tag             =   "Dato"
      Text            =   "Cbo"
      Top             =   525
      Width           =   5040
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   5325
      TabIndex        =   3
      Top             =   120
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "acepta"
            Object.ToolTipText     =   "Aceptar"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
   End
   Begin VB.Label LblTipo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblTipo"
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
      Left            =   4050
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   150
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.Label LblEtiqueta 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      TabIndex        =   2
      Top             =   150
      Width           =   4395
   End
   Begin VB.Label LblID 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDJEE"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2775
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   75
      Visible         =   0   'False
      Width           =   540
   End
End
Attribute VB_Name = "FrmEscojer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Ya As Integer
Private Tecla As Boolean
Private objFunciones As ClsFunciones

Private Sub LlenarRegistros()
    Dim sConsulta As String, I As Integer
    
    LblTipo.Caption = TConsulta.Tabla
    
    If TConsulta.Tabla = TblTipoExpediente Then
        sConsulta = "SELECT codigo, nombre FROM Tipo ORDER BY nombre"
        LblEtiqueta.Caption = "Tipo de Expediente"
    ElseIf TConsulta.Tabla = TblRegion Then
        sConsulta = "SELECT ubiregion AS codigo, region AS nombre FROM UbigeoP " & _
        "WHERE provincia IS NULL ORDER BY region"
        LblEtiqueta.Caption = "Región"
    ElseIf TConsulta.Tabla = TblProvincia Then
        sConsulta = "SELECT ubiprovincia AS codigo, provincia AS nombre FROM UbigeoP " & _
        "WHERE (distrito IS NULL) AND (ubiprovincia > 0) AND ubiregion = '?' ORDER BY provincia"
        sConsulta = objFunciones.Parametros(sConsulta, TConsulta.ID)
        LblEtiqueta.Caption = "Provincia"
    ElseIf TConsulta.Tabla = TblDistrito Then
        sConsulta = "SELECT ubidistrito AS codigo , distrito AS nombre FROM UbigeoP " & _
        "WHERE (ubidistrito > 0) AND ubiregion = '?' AND ubiprovincia = '?' ORDER BY distrito"
        sConsulta = objFunciones.Parametros(sConsulta, TConsulta.ID, TConsulta.IDD)
        LblEtiqueta.Caption = "Distrito"
    ElseIf TConsulta.Tabla = TblMateria Then
        sConsulta = "SELECT codigo, nombre FROM Materia ORDER BY nombre "
        LblEtiqueta.Caption = "Materia"
        Call objFunciones.AnchoComboBox(Cbo, 500)
    ElseIf TConsulta.Tabla = tblJuzgado Then
        sConsulta = "SELECT codigo, nombre FROM Juzgado ORDER BY nombre "
        LblEtiqueta.Caption = "Juzgado"
        Call objFunciones.AnchoComboBox(Cbo, 500)
    ElseIf TConsulta.Tabla = TblFiscalia Then
        sConsulta = "SELECT codigo, nombre FROM Fiscalia ORDER BY nombre "
        LblEtiqueta.Caption = "Fiscalia"
        Call objFunciones.AnchoComboBox(Cbo, 500)
    ElseIf TConsulta.Tabla = TblNaturaleza Then
        sConsulta = "SELECT codigo, nombre FROM Naturaleza ORDER BY nombre "
        LblEtiqueta.Caption = "Naturaleza"
    ElseIf TConsulta.Tabla = TblEstado Then
        sConsulta = "SELECT codigo, nombre FROM Estado ORDER BY nombre "
        LblEtiqueta.Caption = "Estado"
        Call objFunciones.AnchoComboBox(Cbo, 500)
    ElseIf TConsulta.Tabla = TblProceso Then
        sConsulta = objFunciones.Parametros("SELECT codigo, nombre FROM Proceso WHERE idnaturaleza = ? ORDER BY nombre", _
        TConsulta.ID)
        LblEtiqueta.Caption = "Proceso"
    ElseIf TConsulta.Tabla = TblArea Then
        sConsulta = "SELECT codigo, nombre FROM Area "
        LblEtiqueta.Caption = "Area"
        Call objFunciones.AnchoComboBox(Cbo, 500)
    End If
    
    Dim Rs As ADODB.Recordset, objConexion As New ClsConexion
    Set Rs = objConexion.Consulta(sConsulta)
    Cbo.Clear
    If Rs.RecordCount > 0 Then Rs.MoveFirst
    For I = 0 To Rs.RecordCount - 1
        Cbo.AddItem "" & Rs!Nombre
        Cbo.ItemData(Cbo.NewIndex) = "" & Rs!Codigo
        Rs.MoveNext
    Next I
    Rs.Close
    
    If Cbo.ListCount = 0 Then Cbo.Enabled = False
    
End Sub

Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "acepta"
        Call PAceptar
    Case "sale":
        TConsulta.Pin = False
        Unload Me
        Set FrmEscojer = Nothing
    End Select
End Sub

Private Sub Cbo_Change()
    
    If Ya = 0 Then Exit Sub
    Static YaEstoy As Boolean
    On Local Error Resume Next
    If Not YaEstoy Then
        YaEstoy = True
        objFunciones.UnCombo_Change Cbo.Text, Cbo
        YaEstoy = False
    End If
    Err = 0
    If Cbo.ListIndex <> -1 Then LblID.Caption = Cbo.ItemData(Cbo.ListIndex)
    
    
    
End Sub

Private Sub Cbo_Click()
    
    If Ya = 0 Then Exit Sub
    If Cbo.ListIndex = -1 Then Exit Sub
    LblID.Caption = Cbo.ItemData(Cbo.ListIndex)
    
End Sub

Private Sub Cbo_GotFocus()
    
    Call objFunciones.DespliegaComboBox(Cbo.hwnd)
End Sub

Private Sub Cbo_KeyDown(KeyCode As Integer, Shift As Integer)
    objFunciones.unCombo_KeyDown KeyCode
    If KeyCode = 13 Then
        Call PAceptar
    End If
End Sub

Private Sub Cbo_KeyPress(KeyAscii As Integer)
    objFunciones.unCombo_KeyPress KeyAscii
End Sub

Private Sub Cbo_LostFocus()
    objFunciones.UnCombo_Change Cbo.Text, Cbo, True
End Sub


Private Sub Form_Activate()
    If Cbo.Enabled = True Then Cbo.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    Set objFunciones = New ClsFunciones
    Ya = 0
    Tecla = True
    Call LlenarRegistros
    Barra.ImageList = FrmDibujos.Image48
    Barra.Buttons("sale").Image = "sale"
    Barra.Buttons("acepta").Image = "acepto"
    
    TConsulta.Pin = False
    Cbo.Text = TConsulta.ValorDefecto
    LblID.Caption = TConsulta.IDDefecto
    
    Ya = 1
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Set objFunciones = Nothing
End Sub

Private Sub Form_Resize()
    
    Call objFunciones.PDibujaBorde(Me, 2)
    
End Sub
Private Sub PAceptar()
    If Val(Trim(LblID.Caption)) = 0 Then Exit Sub
    TConsulta.Pin = True
    TConsulta.ID = Val(Trim(LblID.Caption))
    TConsulta.Valor = " " & Trim(Cbo.Text)
    Unload Me
    Set FrmEscojer = Nothing
End Sub
