VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmPersonero 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Personero"
   ClientHeight    =   7065
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   10080
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   10080
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CboTipo 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      ItemData        =   "FrmIntegrante.frx":0000
      Left            =   75
      List            =   "FrmIntegrante.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   375
      Width           =   2145
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   6375
      MaxLength       =   150
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   375
      Width           =   2000
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   6975
      TabIndex        =   17
      Tag             =   "Dato"
      Top             =   7575
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.TextBox TxtApellidoP 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   2325
      MaxLength       =   100
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   375
      Width           =   2000
   End
   Begin VB.TextBox TxtApellidoM 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   4350
      MaxLength       =   100
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   375
      Width           =   2000
   End
   Begin VB.TextBox TxtLE 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   8400
      MaxLength       =   8
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   375
      Width           =   1620
   End
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   930
      Left            =   75
      TabIndex        =   15
      Top             =   6000
      Width           =   9930
      Begin VB.CommandButton CmdPadron 
         Appearance      =   0  'Flat
         Caption         =   "&Padron"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   8100
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Actualizar Candidato"
         Top             =   300
         Width           =   780
      End
      Begin VB.CommandButton CmdGrabar 
         Appearance      =   0  'Flat
         Caption         =   "&Graba"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   75
         Picture         =   "FrmIntegrante.frx":0004
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Grabar registro"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdSalir 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Sale"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   9300
         Picture         =   "FrmIntegrante.frx":1266
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   1275
         Picture         =   "FrmIntegrante.frx":1F30
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Cancelar operacion"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdEditar 
         Appearance      =   0  'Flat
         Caption         =   "Edi&ta"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   675
         Picture         =   "FrmIntegrante.frx":3192
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Editar registro"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdEliminar 
         Appearance      =   0  'Flat
         Caption         =   "D&elete"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   1875
         Picture         =   "FrmIntegrante.frx":3E5C
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar registro"
         Top             =   75
         Width           =   550
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmIntegrante.frx":50BE
      Height          =   5025
      Left            =   75
      TabIndex        =   16
      Top             =   900
      Width           =   9930
      _ExtentX        =   17515
      _ExtentY        =   8864
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   21
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   1
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&Tipo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   75
      TabIndex        =   0
      Tag             =   "No"
      Top             =   75
      Width           =   465
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "ID"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   7725
      TabIndex        =   19
      Top             =   7575
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   6375
      TabIndex        =   6
      Tag             =   "No"
      Top             =   75
      Width           =   900
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Apellido &Paterno"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   2325
      TabIndex        =   2
      Tag             =   "No"
      Top             =   75
      Width           =   1785
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Apellido &Materno"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   4350
      TabIndex        =   4
      Tag             =   "No"
      Top             =   75
      Width           =   1845
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&LE/DNI"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   8400
      TabIndex        =   8
      Tag             =   "No"
      Top             =   75
      Width           =   765
   End
   Begin VB.Label LblIDOrganizacion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDORGANIZACION"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   5325
      TabIndex        =   18
      Top             =   7425
      Visible         =   0   'False
      Width           =   1680
   End
End
Attribute VB_Name = "FrmPersonero"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGO As Double, IDORGANIZACION As Double
Private IDTIPO As String, NOMBRE As String
Private APELLIDOP As String, APELLIDOM As String, LE As String




Private Sub CboTipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then TxtLE.SetFocus
End Sub


Private Sub CmdEditar_Click()
  Grabar = 2
    
  Marca = RsA.Bookmark
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  Call MoverCursor
  TxtCodigo.Locked = True
  TxtNombre.SetFocus
  CmdEditar.Enabled = False
  DataGrid1.Enabled = False
End Sub

Private Sub CmdEliminar_Click()
  If MsgBox("Seguro que desea eliminar el registro", 4, "Eliminar") = 6 Then
     CODIGO = 0 & RsA!CODIGO
     If TConsulta.NOMBRE = "Personero" Then
        sSql = "DELETE FROM Personero WHERE CODIGO = ?"
        Cmd.CommandText = SQLParams(sSql, CODIGO)
        Cmd.Execute
        Call Actualizar(" WHERE Personero.idorganizacion = " & Val(Trim(LblIDOrganizacion.Caption)))
       ElseIf TConsulta.NOMBRE = "IntegranteJurado" Then
        sSql = "DELETE FROM IntegranteJurado WHERE CODIGO = ?"
        Cmd.CommandText = SQLParams(sSql, CODIGO)
        Cmd.Execute
        Call Actualizar(" WHERE IntegranteJurado.idjurado = " & Val(Trim(LblIDOrganizacion.Caption)))
     End If
     
     
     If RsA.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
     End If
  End If
End Sub


Private Sub CmdGrabar_Click()


  If Val(Trim(LblIDOrganizacion.Caption)) <= 0 Then
     MsgBox ("Ingrese")
     Exit Sub
  End If
  If Trim(CboTipo.Text) = "" Or CboTipo.ListIndex = -1 Then
     MsgBox ("Por favor ingrese Tipo")
     Exit Sub
  End If
  If Trim(TxtNombre.Text) = "" Then
     MsgBox ("Por favor ingrese nombre")
     Exit Sub
  End If
  
    Call Variables
  If PVerifica = True Then Exit Sub

  If Grabar = 1 Then
     If TConsulta.NOMBRE = "Personero" Then
        sSql = "INSERT INTO Personero (idorganizacion, idtipo, nombre, apellidop, apellidom, " & _
        "le) VALUES ('?','?','?','?','?','?')"
        Cmd.CommandText = SQLParams(sSql, IDORGANIZACION, IDTIPO, NOMBRE, APELLIDOP, APELLIDOM, LE)
        Cmd.Execute
     Call Actualizar(" WHERE Personero.idorganizacion = " & Val(Trim(LblIDOrganizacion.Caption)))
     ElseIf TConsulta.NOMBRE = "IntegranteJurado" Then
        sSql = "INSERT INTO IntegranteJurado (idjurado, idtipo, nombre, apellidop, apellidom, " & _
        "le) VALUES ('?','?','?','?','?','?')"
        Cmd.CommandText = SQLParams(sSql, IDORGANIZACION, IDTIPO, NOMBRE, APELLIDOP, APELLIDOM, LE)
        Cmd.Execute
        Call Actualizar(" WHERE IntegranteJurado.idjurado = " & Val(Trim(LblIDOrganizacion.Caption)))
    End If
    
    ElseIf Grabar = 2 Then
    If TConsulta.NOMBRE = "Personero" Then
       sSql = "UPDATE Personero SET idtipo = '?', nombre = '?', apellidop = '?', " & _
       "apellidom = '?', le = '?' WHERE codigo = ? "
       Cmd.CommandText = SQLParams(sSql, IDTIPO, NOMBRE, APELLIDOP, APELLIDOM, LE, CODIGO)
       Cmd.Execute
      Call Actualizar(" WHERE Personero.idorganizacion = " & Val(Trim(LblIDOrganizacion.Caption)))
      ElseIf TConsulta.NOMBRE = "IntegranteJurado" Then
       sSql = "UPDATE IntegranteJurado SET idtipo = '?', nombre = '?', apellidop = '?', " & _
       "apellidom = '?', le = '?' WHERE codigo = ? "
       Cmd.CommandText = SQLParams(sSql, IDTIPO, NOMBRE, APELLIDOP, APELLIDOM, LE, CODIGO)
       Cmd.Execute
       Call Actualizar(" WHERE IntegranteJurado.idjurado = " & Val(Trim(LblIDOrganizacion.Caption)))
    End If
    
  End If
 
  

  Call PObj(Me, Blanquea)
  DataGrid1.Enabled = True

  TxtCodigo.Locked = True
  CboTipo.ListIndex = 0
  CboTipo.SetFocus
  Grabar = 1

  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)


End Sub






Private Sub CmdPadron_Click()
  FrmPadron.Show vbModal
End Sub



Private Sub CmdRevertir_Click()
  Grabar = 1
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)
  DataGrid1.Enabled = True
  Call PObj(Me, Blanquea)
  CboTipo.ListIndex = 0
  If RsA.RecordCount = 0 Then
     Call BotonesMantenimiento(False)
  End If
End Sub
Private Sub CmdSalir_Click()
  Unload Me
End Sub





Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()

  If TConsulta.NOMBRE = "Personero" Then
     Call Actualizar(" WHERE Personero.idorganizacion = " & TConsulta.ID)
     Me.Caption = "Personeros"
    ElseIf TConsulta.NOMBRE = "IntegranteJurado" Then
     Call Actualizar(" WHERE IntegranteJurado.idjurado = " & TConsulta.ID)
     Me.Caption = "Integrantes del Jurado Electoral Especial"
  End If
  
  LblIDOrganizacion.Caption = TConsulta.ID
  Call LlenarRegistros
  Grabar = 1
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)
  TxtCodigo.Locked = True
  If RsA.RecordCount = 0 Then
     Call BotonesGrabar(False)
     Call BotonesMantenimiento(False)
  End If
 
  Call PConectaPadron(True)
 
End Sub
Private Sub LlenarRegistros()


  If TConsulta.NOMBRE = "Personero" Then
     sSql = "SELECT TipoPersonero.codigo AS codigo, TipoPersonero.nombre AS nombre FROM TipoPersonero " & _
     "ORDER BY TipoPersonero.nombre"
    ElseIf TConsulta.NOMBRE = "IntegranteJurado" Then
     sSql = "SELECT TipoIntegranteJurado.codigo AS codigo, TipoIntegranteJurado.nombre AS nombre FROM TipoIntegranteJurado " & _
     "ORDER BY TipointegranteJurado.nombre"
  End If
  
  If RsC.State = adStateOpen Then RsC.Close
  RsC.Source = sSql: RsC.Open
  CboTipo.Clear
  If RsC.RecordCount > 0 Then RsC.MoveFirst
  For i = 0 To RsC.RecordCount - 1
      CboTipo.AddItem "" & RsC!NOMBRE
      CboTipo.ItemData(CboTipo.NewIndex) = "" & RsC!CODIGO
      RsC.MoveNext
  Next i
  RsC.Close
  If CboTipo.ListCount <> 0 Then CboTipo.ListIndex = 0


End Sub



Public Sub BotonesMantenimiento(Estado As Boolean)
    CmdEditar.Enabled = Estado: CmdEliminar.Enabled = Estado
    'CmdBuscar.Enabled = Estado: CmdOrdenar.Enabled = Estado
   
   ' If Grabar = 1 Or Grabar = 2 Then
   '  ' CmdBuscar.Enabled = False
    ' Else
      'CmdBuscar.Enabled = True
  ' End If
End Sub
Private Sub Variables()
  CODIGO = Val(Trim(TxtCodigo.Text))
  IDORGANIZACION = Val(Trim(LblIDOrganizacion.Caption))
  IDTIPO = CboTipo.ItemData(CboTipo.ListIndex)
  NOMBRE = UCase(PCaracter(Trim(TxtNombre.Text)))
  APELLIDOP = UCase(PCaracter(Trim(TxtApellidoP.Text)))
  APELLIDOM = UCase(PCaracter(Trim(TxtApellidoM.Text)))
  LE = Trim(TxtLE.Text)
   
End Sub
Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdRevertir.Enabled = Estado

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Call PConectaPadron(False)
  If RsA.State = adStateOpen Then RsA.Close
  Grabar = 1
End Sub
Private Sub Form_Resize()
  Call PosicionarControles
    If CboTipo.Visible = True Then CboTipo.SetFocus
End Sub






Private Sub Actualizar(Optional sCriterio As String = "")

      'On Error Resume Next
    
      If RsA.State = adStateOpen Then RsA.Close
      
      If TConsulta.NOMBRE = "Personero" Then
      
        sSql = "SELECT Personero.codigo AS codigo, Personero.idorganizacion AS idorganizacion, " & _
        "Personero.idtipo AS idtipo, TipoPersonero.nombre AS tipo, " & _
        "Personero.apellidop + ' ' + Personero.apellidom + ', ' + Personero.nombre AS nombrecompleto, " & _
        "Personero.le AS le, Personero.nombre AS Nombre, Personero.apellidop AS Apellidop, " & _
        "Personero.apellidom AS Apellidom " & _
        "FROM Personero LEFT JOIN TipoPersonero ON Personero.idtipo = TipoPersonero.codigo " & _
        "? ORDER BY TipoPersonero.idtipo "
      
      ElseIf TConsulta.NOMBRE = "IntegranteJurado" Then
      
        sSql = "SELECT IntegranteJurado.codigo AS codigo, IntegranteJurado.idjurado AS idjurado, " & _
        "IntegranteJurado.idtipo AS idtipo, TipoIntegranteJurado.nombre AS tipo, " & _
        "IntegranteJurado.apellidop + ' ' + IntegranteJurado.apellidom + ', ' + IntegranteJurado.nombre AS nombrecompleto, " & _
        "IntegranteJurado.le AS le, IntegranteJurado.nombre AS Nombre, IntegranteJurado.apellidop AS Apellidop, " & _
        "IntegranteJurado.apellidom AS Apellidom " & _
        "FROM IntegranteJurado LEFT JOIN TipoIntegranteJurado ON IntegranteJurado.idtipo = TipoIntegranteJurado.codigo " & _
        "? ORDER BY TipoIntegranteJurado.idtipo "
      
      End If
      
      RsA.Source = SQLParams(sSql, sCriterio)
      RsA.Open
      Set DataGrid1.DataSource = RsA
      DataGrid1.Columns(0).Width = 0
      DataGrid1.Columns(1).Width = 0
      DataGrid1.Columns(2).Width = 0
      DataGrid1.Columns(3).Width = 2000
      DataGrid1.Columns(3).Caption = "Tipo"
      DataGrid1.Columns(4).Caption = "Apellidos y Nombres"
      DataGrid1.Columns(4).Width = 4700
      DataGrid1.Columns(5).Caption = "LE/DNI"
      DataGrid1.Columns(5).Width = 1300
      DataGrid1.Columns(6).Width = 0
      DataGrid1.Columns(7).Width = 0
      DataGrid1.Columns(8).Width = 0
      
    'On Error GoTo 0

  
End Sub

Private Sub MoverCursor()
  If RsA.State = adStateClosed Then Exit Sub
  If RsA.RecordCount = 0 Then Exit Sub
  If RsA.EOF = True Then Exit Sub
  
   TxtCodigo.Text = "" & RsA!CODIGO
   
   If Not IsNull(RsA!TIPO) = True Then
      CboTipo.Text = "" & Trim(RsA!TIPO)
     Else
      CboTipo.ListIndex = -1
   End If
   
   TxtNombre.Text = "" & RsA!NOMBRE
   TxtApellidoP.Text = "" & RsA!APELLIDOP
   TxtApellidoM.Text = "" & RsA!APELLIDOM
   TxtLE.Text = "" & RsA!LE
End Sub

Private Sub PosicionarControles()
 ' FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 50

  'FraBuscar.Move FraBotones.Left, FraBotones.Top

End Sub

Private Sub PActualizaCandidato()
 If Cn2.State = adStateClosed Then Exit Sub
    If RsPadron.State = adStateOpen Then RsPadron.Close
    sSql = "SELECT nombre, apepat, apemat, codsex FROM Padron " & _
           "WHERE numdle = '?' "
    RsPadron.Source = SQLParams(sSql, Trim(TxtLE.Text))
    RsPadron.Open

  If RsPadron.RecordCount <> 0 Then
     TxtNombre.Text = "" & RsPadron!NOMBRE
     TxtApellidoP.Text = "" & RsPadron!apepat
     TxtApellidoM.Text = "" & RsPadron!apemat
     CmdGrabar.SetFocus
  End If
  RsPadron.Close
  
  
End Sub


Private Sub TxtLE_KeyDown(KeyCode As Integer, Shift As Integer)
 If Grabar = 0 Then Exit Sub
  
  If KeyCode = 13 Then
     Call PActualizaCandidato
  End If
End Sub




Private Function PVerifica() As Boolean
PVerifica = False

If RsC.State = adStateOpen Then RsC.Close
sSql = "Select codigo FROM Personero WHERE idtipo = '?' AND idorganizacion = '?'"
RsC.Source = SQLParams(sSql, IDTIPO, Val(Trim(LblIDOrganizacion.Caption)))
RsC.Open

If RsC.RecordCount > 0 Then
   PVerifica = True
   MsgBox ("Ya existe un Personero " & CboTipo.Text)
End If
RsC.Close
End Function

Private Sub TxtLE_KeyPress(KeyAscii As Integer)
 KeyAscii = FNum(KeyAscii)
End Sub
