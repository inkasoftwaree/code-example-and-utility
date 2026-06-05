VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmEstadoCandidato 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   5355
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   8445
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   5355
   ScaleWidth      =   8445
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdColor 
      BackColor       =   &H000040C0&
      Height          =   390
      Left            =   750
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   1125
      Width           =   915
   End
   Begin VB.OptionButton OptActivo 
      BackColor       =   &H00000000&
      Caption         =   "ACTIVO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   75
      TabIndex        =   22
      Top             =   1635
      Value           =   -1  'True
      Width           =   2790
   End
   Begin VB.OptionButton OptActivo 
      BackColor       =   &H00000000&
      Caption         =   "NO ACTIVO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   75
      TabIndex        =   21
      Top             =   1860
      Width           =   2565
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   75
      MaxLength       =   150
      TabIndex        =   20
      Tag             =   "Dato"
      Top             =   675
      Width           =   4305
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   3300
      TabIndex        =   19
      Tag             =   "Dato"
      Top             =   1125
      Width           =   1095
   End
   Begin VB.Frame FraBuscar 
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
      Height          =   840
      Left            =   90
      TabIndex        =   15
      Top             =   6750
      Visible         =   0   'False
      Width           =   4305
      Begin VB.CommandButton CmdCancelar 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   3675
         Picture         =   "FrmEstadoCandidato.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Revertir Operacion"
         Top             =   75
         Width           =   600
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "N&OMBRE"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   75
         TabIndex        =   17
         Top             =   375
         Value           =   -1  'True
         Width           =   1320
      End
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1500
         TabIndex        =   16
         Top             =   300
         Width           =   1815
      End
   End
   Begin VB.Frame FraOrdenar 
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
      Height          =   840
      Left            =   0
      TabIndex        =   12
      Top             =   5475
      Visible         =   0   'False
      Width           =   4305
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "NO&MBRE"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   150
         TabIndex        =   14
         Top             =   300
         Width           =   1260
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&CODIGO"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   0
         Left            =   150
         TabIndex        =   13
         Top             =   75
         Visible         =   0   'False
         Width           =   1260
      End
   End
   Begin VB.CommandButton CmdNavegar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   0
      Left            =   2325
      Picture         =   "FrmEstadoCandidato.frx":1262
      Style           =   1  'Graphical
      TabIndex        =   11
      TabStop         =   0   'False
      ToolTipText     =   "Primer Registros"
      Top             =   3900
      Width           =   450
   End
   Begin VB.CommandButton CmdNavegar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   1
      Left            =   2850
      Picture         =   "FrmEstadoCandidato.frx":19B3
      Style           =   1  'Graphical
      TabIndex        =   10
      TabStop         =   0   'False
      ToolTipText     =   "Anterior Registros"
      Top             =   3900
      Width           =   450
   End
   Begin VB.CommandButton CmdNavegar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   2
      Left            =   3375
      Picture         =   "FrmEstadoCandidato.frx":212B
      Style           =   1  'Graphical
      TabIndex        =   9
      TabStop         =   0   'False
      ToolTipText     =   "Siguiente Registro"
      Top             =   3900
      Width           =   450
   End
   Begin VB.CommandButton CmdNavegar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   3
      Left            =   3900
      Picture         =   "FrmEstadoCandidato.frx":289B
      Style           =   1  'Graphical
      TabIndex        =   8
      TabStop         =   0   'False
      ToolTipText     =   "Ultimo Registro Registro"
      Top             =   3900
      Width           =   450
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
      Height          =   840
      Left            =   75
      TabIndex        =   0
      Top             =   4425
      Width           =   4305
      Begin VB.CommandButton CmdEdita 
         Appearance      =   0  'Flat
         Caption         =   "E&dita"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   660
         Picture         =   "FrmEstadoCandidato.frx":2FE5
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Editar Cabecera del Expediente"
         Top             =   60
         Width           =   600
      End
      Begin VB.CommandButton CmdGraba 
         Appearance      =   0  'Flat
         Caption         =   "&Grab"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   60
         Picture         =   "FrmEstadoCandidato.frx":3CAF
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Grabar"
         Top             =   60
         Width           =   600
      End
      Begin VB.CommandButton CmdSalir 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Sale"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   3660
         Picture         =   "FrmEstadoCandidato.frx":4271
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Salir del Formulario"
         Top             =   60
         Width           =   600
      End
      Begin VB.CommandButton CmdEliminar 
         Appearance      =   0  'Flat
         Caption         =   "D&elet"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   3060
         Picture         =   "FrmEstadoCandidato.frx":4F3B
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar Registro"
         Top             =   60
         Width           =   600
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   1260
         Picture         =   "FrmEstadoCandidato.frx":619D
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Revertir Operacion"
         Top             =   60
         Width           =   600
      End
      Begin VB.CommandButton CmdOrdenar 
         Appearance      =   0  'Flat
         Caption         =   "&Orde"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   1860
         Picture         =   "FrmEstadoCandidato.frx":73FF
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Buscar Registro"
         Top             =   60
         Width           =   600
      End
      Begin VB.CommandButton CmdBuscar 
         Appearance      =   0  'Flat
         Caption         =   "&Busc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   2460
         Picture         =   "FrmEstadoCandidato.frx":8661
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Seleccionar Ubicacion"
         Top             =   60
         Width           =   600
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmEstadoCandidato.frx":932B
      Height          =   5010
      Left            =   4500
      TabIndex        =   23
      Top             =   300
      Width           =   3900
      _ExtentX        =   6879
      _ExtentY        =   8837
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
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
         MarqueeStyle    =   4
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label LblTitulo 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "ESTADO DE CANDIDATOS ELECTOS"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   0
      TabIndex        =   27
      Top             =   0
      Width           =   8430
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&COLOR"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   25
      Top             =   1275
      Width           =   600
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&NOMBRE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   24
      Top             =   375
      Width           =   735
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmEstadoCandidato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGO As Integer, NOMBRE As String, COLOR As String
Private ACTIVO As String * 1
Private Criterio As String
Private CRITERIOBUSCAR As String



Private Sub CmdBuscar_Click()
  FraBuscar.Visible = True
  FraBotones.Visible = False
  FraOrdenar.Visible = False
  TxtBuscar.SetFocus
End Sub

Private Sub CmdCancelar_Click()
  FraBuscar.Visible = False
  FraBotones.Visible = True
End Sub

Private Sub Actualizar(Optional sCriterio As String = "")

  PConsulta 1, SQLParams("SELECT TOP 50 TipoEstadoElecto.codigo AS codigo, " & _
  "TipoEstadoElecto.nombre AS NOMBRE, TipoEstadoElecto.color AS color, " & _
  "TipoEstadoElecto.activo as activo FROM TipoEstadoElecto " & _
  "WHERE TipoEstadoElecto.codigo <> '0'  ? ORDER BY TipoEstadoElecto.nombre", sCriterio)

  Set DataGrid1.DataSource = Rs1
  DataGrid1.Columns(0).Width = 0
  DataGrid1.Columns(1).Width = 3000
  DataGrid1.Columns(2).Width = 0
  DataGrid1.Columns(3).Width = 0
  
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEdita.Enabled = Estado: CmdEliminar.Enabled = Estado
  CmdBuscar.Enabled = Estado: CmdOrdenar.Enabled = Estado

  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  
  If Grabar = 2 Then
     CmdBuscar.Enabled = False
   Else
     CmdBuscar.Enabled = True
  End If
  
End Sub

Private Sub CmdColor_Click()
   FrmPrincipal.Cajacomun.ShowColor
   CmdColor.BackColor = FrmPrincipal.Cajacomun.COLOR
   
End Sub

Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  On Error Resume Next
     Select Case Index
            Case 0: If Rs1.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs1.MoveFirst
            Case 1: Rs1.Move -1:
                    If Rs1.BOF = True Then Rs1.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 2: Rs1.Move 1:
                    If Rs1.EOF = True Then Rs1.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 3: If Rs1.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs1.MoveLast
     End Select
  On Error GoTo 0
End Sub
Private Sub CmdOrdenar_Click()
  FraBotones.Visible = False
  FraOrdenar.Visible = True
End Sub




Private Sub CmdEdita_Click()
  Grabar = 2
  Call MoverCursor
  DataGrid1.Enabled = False
  TxtCodigo.Locked = True
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  CmdEdita.Enabled = False
  TxtNombre.SetFocus

End Sub

Private Sub CmdEliminar_Click()

 If Rs1.State = adStateClosed Then Exit Sub
 If Rs1.RecordCount = 0 Then Exit Sub
  If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
  
       PConsulta 0, SQLParams("SELECT TOP 10 Candidato.idestado FROM Candidato " & _
        "WHERE Candidato.idestado = '?'", 0 & Rs1!CODIGO)
        If RsC.RecordCount > 0 Then
           MsgBox ("No se puede eliminar, esta enlazado")
           Exit Sub
        End If
  
        PEjecuta SQLParams("DELETE FROM Clase WHERE CODIGO = ?", CODIGO)
        
     Call Actualizar
     Call BotonesMantenimiento(True)
     Call BotonesGrabar(False)
     If Rs1.RecordCount <= 0 Then
        Call BotonesMantenimiento(False)
     End If
  End If
  
End Sub

Private Sub CmdGraba_Click()
  If Trim(TxtNombre.Text) = "" Then
     MsgBox ("Por favor Ingrese Nombre")
     Exit Sub
  End If
  
  Call Variables
  
  If Grabar = 1 Then
        PEjecuta SQLParams("INSERT INTO TipoEstadoElecto (nombre,color,activo) VALUES ('?','?','?')", _
        NOMBRE, COLOR, ACTIVO)
    ElseIf Grabar = 2 Then
        PEjecuta SQLParams("UPDATE TipoEstadoElecto SET nombre = '?', color = '?', activo = '?' WHERE codigo = ?", _
        NOMBRE, COLOR, ACTIVO, CODIGO)
        CODIGO = Val(Trim(TxtCodigo.Text))
  End If
                 
  Call Actualizar
  DataGrid1.Enabled = True
  Call PObj(Me, True, True)
  
  TxtCodigo.Locked = True
  TxtNombre.SetFocus
  
  Grabar = 1
  
  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)
  
End Sub

Private Sub CmdRevertir_Click()
    Grabar = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    Call PObj(Me, True, True)
    DataGrid1.Enabled = True
    If Rs1.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If

    TxtNombre.SetFocus

End Sub

Private Sub CmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Initialize()
  DataGrid1.Splits(0).Size = 650
  DataGrid1.Splits(0).AllowSizing = False
  DataGrid1.Splits(0).SizeMode = dbgExact
End Sub
  
Private Sub Form_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
  Grabar = 1
  Call PObj(Me, Ambos, True)
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)

  Call Actualizar
  
  Me.Height = 6000
  Me.Width = 9000
  
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub
Private Sub MoverCursor()

  If Rs1.State = adStateClosed Then Exit Sub
  If Rs1.EOF = True Or Rs1.BOF = True Then Exit Sub
  
  TxtCodigo.Text = "" & Rs1!CODIGO
  
  TxtNombre.Text = "" & Rs1!NOMBRE
  
On Error Resume Next
  CmdColor.BackColor = "" & Rs1!COLOR
On Error GoTo 0
  If Not IsNull(Rs1!ACTIVO) Then
     If Val(Rs1!ACTIVO) = 1 Then OptActivo(0).Value = True
     If Val(Rs1!ACTIVO) = 0 Then OptActivo(1).Value = True
  End If

  

  
End Sub

Private Sub Variables()

  CODIGO = Val(Trim(TxtCodigo.Text))
  NOMBRE = UCase(Trim(TxtNombre.Text))
  COLOR = CmdColor.BackColor
  ACTIVO = IIf(OptActivo(0).Value = True, "1", "0")
  

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If Grabar = 2 Then
     Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
     If Resp = vbYes Then
        If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGraba_Click
       ElseIf Resp = vbCancel Then
        Cancel = True
        Exit Sub
     End If
  End If
  Call Cerrar
  
End Sub



Private Sub OptB_Click(Index As Integer)
    TxtBuscar.SetFocus
End Sub

Private Sub OptO_Click(Index As Integer)
  If OptO(0).Value = True Then Campo = "codigo"
  If OptO(1).Value = True Then Campo = "nombre"
  Rs1.Sort = Campo
  FraBotones.Visible = True
  FraOrdenar.Visible = False
  For i = 0 To OptO.Count - 1
      OptO(i).Value = False
  Next i
End Sub



Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)

  If KeyCode = 13 Then
     
     If Trim(TxtBuscar.Text) = "" Then Exit Sub
     
     If OptB(0).Value = True Then Criterio = " AND nombre LIKE  '%" & Trim(TxtBuscar.Text) & "%' "
     
     CRITERIOBUSCAR = Criterio
          
     Call Actualizar(Criterio)
                      
     FraBuscar.Visible = False
     FraBotones.Visible = True

     Call BotonesMantenimiento(True)
              
     If Rs1.RecordCount = 0 Then
        MnuMensaje.Caption = "No se encontraron coincidencias"
        PopupMenu Mensaje, , Me.Width, 0
        Call BotonesMantenimiento(False)
     End If
     TxtBuscar.Text = ""
     
  End If
  
End Sub




