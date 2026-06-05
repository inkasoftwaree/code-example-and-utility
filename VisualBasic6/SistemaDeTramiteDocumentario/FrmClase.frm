VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmClase 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Personeros de la Organizacion"
   ClientHeight    =   6735
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8925
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmClase.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6735
   ScaleWidth      =   8925
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraExpediente 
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
      Height          =   645
      Left            =   60
      TabIndex        =   33
      Top             =   960
      Visible         =   0   'False
      Width           =   2115
      Begin VB.OptionButton OptExpediente 
         BackColor       =   &H00000000&
         Caption         =   "Sin Expediente"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   1
         Left            =   60
         MaskColor       =   &H8000000A&
         TabIndex        =   35
         Top             =   345
         Width           =   2010
      End
      Begin VB.OptionButton OptExpediente 
         BackColor       =   &H00000000&
         Caption         =   "Con Expediente"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   0
         Left            =   60
         MaskColor       =   &H8000000A&
         TabIndex        =   34
         Top             =   120
         Value           =   -1  'True
         Width           =   2010
      End
   End
   Begin VB.Frame FraEstadoDefault 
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
      Height          =   645
      Left            =   2340
      TabIndex        =   29
      Top             =   1680
      Visible         =   0   'False
      Width           =   2115
      Begin VB.OptionButton OptDefault 
         BackColor       =   &H00000000&
         Caption         =   "Por Defecto"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   1
         Left            =   60
         MaskColor       =   &H8000000A&
         TabIndex        =   30
         Top             =   345
         Width           =   1590
      End
      Begin VB.OptionButton OptDefault 
         BackColor       =   &H00000000&
         Caption         =   "Nomal"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   0
         Left            =   60
         MaskColor       =   &H8000000A&
         TabIndex        =   0
         Top             =   120
         Value           =   -1  'True
         Width           =   1590
      End
   End
   Begin VB.Frame FraEstado 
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
      Height          =   645
      Left            =   60
      TabIndex        =   26
      Top             =   1680
      Visible         =   0   'False
      Width           =   2115
      Begin VB.OptionButton OptGuarda 
         BackColor       =   &H00000000&
         Caption         =   "Pendiente (Visto)"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   0
         Left            =   60
         MaskColor       =   &H8000000A&
         TabIndex        =   28
         Top             =   120
         Value           =   -1  'True
         Width           =   2010
      End
      Begin VB.OptionButton OptGuarda 
         BackColor       =   &H00000000&
         Caption         =   "Archivo (Oculto)"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   1
         Left            =   60
         MaskColor       =   &H8000000A&
         TabIndex        =   27
         Top             =   345
         Width           =   2010
      End
   End
   Begin VB.CommandButton CmdMenu 
      Appearance      =   0  'Flat
      Caption         =   "&Menu"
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
      Left            =   120
      Picture         =   "FrmClase.frx":261A
      Style           =   1  'Graphical
      TabIndex        =   24
      TabStop         =   0   'False
      ToolTipText     =   "Eliminar Registro"
      Top             =   2520
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.CommandButton CmdNavegar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   0
      Left            =   2325
      Picture         =   "FrmClase.frx":2EE4
      Style           =   1  'Graphical
      TabIndex        =   22
      TabStop         =   0   'False
      ToolTipText     =   "Primer Registros"
      Top             =   2850
      Width           =   450
   End
   Begin VB.CommandButton CmdNavegar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   1
      Left            =   2850
      Picture         =   "FrmClase.frx":3635
      Style           =   1  'Graphical
      TabIndex        =   21
      TabStop         =   0   'False
      ToolTipText     =   "Anterior Registros"
      Top             =   2850
      Width           =   450
   End
   Begin VB.CommandButton CmdNavegar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   2
      Left            =   3375
      Picture         =   "FrmClase.frx":3DAD
      Style           =   1  'Graphical
      TabIndex        =   20
      TabStop         =   0   'False
      ToolTipText     =   "Siguiente Registro"
      Top             =   2850
      Width           =   450
   End
   Begin VB.CommandButton CmdNavegar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   3
      Left            =   3900
      Picture         =   "FrmClase.frx":451D
      Style           =   1  'Graphical
      TabIndex        =   19
      TabStop         =   0   'False
      ToolTipText     =   "Ultimo Registro Registro"
      Top             =   2850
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
      Height          =   870
      Left            =   120
      TabIndex        =   14
      Top             =   3480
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
         Picture         =   "FrmClase.frx":4C67
         Style           =   1  'Graphical
         TabIndex        =   32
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
         Picture         =   "FrmClase.frx":5531
         Style           =   1  'Graphical
         TabIndex        =   31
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
         Picture         =   "FrmClase.frx":5AF3
         Style           =   1  'Graphical
         TabIndex        =   25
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
         Picture         =   "FrmClase.frx":63BD
         Style           =   1  'Graphical
         TabIndex        =   18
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
         Picture         =   "FrmClase.frx":761F
         Style           =   1  'Graphical
         TabIndex        =   17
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
         Picture         =   "FrmClase.frx":8881
         Style           =   1  'Graphical
         TabIndex        =   16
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
         Picture         =   "FrmClase.frx":9AE3
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Seleccionar Ubicacion"
         Top             =   60
         Width           =   600
      End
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
      Height          =   950
      Left            =   75
      TabIndex        =   6
      Top             =   5550
      Visible         =   0   'False
      Width           =   4335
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
         Picture         =   "FrmClase.frx":A3AD
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Revertir Operacion"
         Top             =   75
         Width           =   600
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Nombre"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   75
         TabIndex        =   8
         Top             =   375
         Value           =   -1  'True
         Width           =   1320
      End
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1500
         TabIndex        =   7
         Top             =   300
         Width           =   1815
      End
   End
   Begin VB.TextBox TxtDetalle 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   3120
      MaxLength       =   5
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   300
      Width           =   1155
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   60
      MaxLength       =   50
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   300
      Width           =   2985
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   810
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   2850
      Width           =   870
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
      Height          =   950
      Left            =   75
      TabIndex        =   10
      Top             =   4425
      Visible         =   0   'False
      Width           =   4335
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Nombre"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   150
         TabIndex        =   13
         Top             =   300
         Width           =   1260
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Codigo"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   0
         Left            =   150
         TabIndex        =   11
         Top             =   75
         Visible         =   0   'False
         Width           =   1260
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmClase.frx":B60F
      Height          =   4260
      Left            =   4500
      TabIndex        =   9
      Top             =   60
      Width           =   4350
      _ExtentX        =   7673
      _ExtentY        =   7514
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   16
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9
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
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Abreviatura"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   3120
      TabIndex        =   3
      Top             =   60
      Width           =   1155
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Codigo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   810
      TabIndex        =   12
      Top             =   2625
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   60
      TabIndex        =   1
      Top             =   60
      Width           =   1395
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmClase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private GRABAR As Integer
Private Codigo As Integer, NOMBRE As String, DETALLE As String, GUARDA As String * 1, SIEMPRE As String * 1
Private CRITERIOBUSCAR As String
Private sSelecionar As String, sUpdate As String, sDelete As String, sInsert As String
Private sBusca As String, sConfirma As String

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
  
  If Rs2.State = adStateOpen Then Rs2.Close
  sSql = sSelecionar
 
  Rs2.Source = SQLParams(sSql, sCriterio)
  Rs2.Open
  Set DataGrid1.DataSource = Rs2
  Call sGrid
  
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEdita.Enabled = Estado: CmdEliminar.Enabled = Estado
  CmdBuscar.Enabled = Estado: CmdOrdenar.Enabled = Estado

  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  
  If GRABAR = 2 Then
     CmdBuscar.Enabled = False
   Else
     CmdBuscar.Enabled = True
  End If
  
End Sub

Private Sub CmdMenu_Click()

  If Rs2.State = adStateClosed Then Exit Sub
  If Rs2.RecordCount = 0 Then Exit Sub
  TConsulta.ID = 0 & Rs2!Codigo
  FrmPrivilegio.Show vbModal
    
End Sub

Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
  On Error Resume Next
     Select Case Index
            Case 0: If Rs2.BOF = True Then mnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs2.MoveFirst
            Case 1: Rs2.Move -1
                    If Rs2.BOF = True Then Rs2.Move 1: mnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje
            Case 2: Rs2.Move 1
                    If Rs2.EOF = True Then Rs2.Move -1:  mnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje
            Case 3: If Rs2.EOF = True Then mnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs2.MoveLast
     End Select
  On Error GoTo 0
End Sub
Private Sub CmdOrdenar_Click()
  FraBotones.Visible = False
  FraOrdenar.Visible = True
End Sub




Private Sub CmdEdita_Click()
  GRABAR = 2
  Call MoverCursor
  DataGrid1.Enabled = False
  TxtCodigo.Locked = True
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  CmdEdita.Enabled = False
  TxtNombre.SetFocus

End Sub

Private Sub CmdEliminar_Click()

 If Rs2.State = adStateClosed Then Exit Sub
 If Rs2.RecordCount = 0 Then Exit Sub
  If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
     Codigo = 0 & Rs2!Codigo
     
     'Pregunta al eliminar
     PConsulta 0, SQLParams(sConfirma, Codigo)
     If RsC.RecordCount > 0 Then
        Resp = MsgBox("No se puede eliminar el registro porque esta asociado a otro registro", vbExclamation)
        RsC.Close: Exit Sub
     End If
     RsC.Close

  
     sSql = sDelete
     cmd.CommandText = SQLParams(sSql, Codigo)
     cmd.Execute

     
     Call Actualizar
     Call BotonesMantenimiento(True)
     Call BotonesGrabar(False)

     If Rs2.RecordCount <= 0 Then
        Call BotonesMantenimiento(False)
     End If
  End If
  
End Sub

Private Sub CmdGraba_Click()
  If Trim(TxtNombre.Text) = "" Then
     MsgBox ("Por favor Ingrese Nombre")
     TxtNombre.SetFocus
     Exit Sub
  End If
  
  Call Variables
  
  If GRABAR = 1 Then
  
     sSql = sInsert
     cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, GUARDA, SIEMPRE)
     cmd.Execute
     
     
    ElseIf GRABAR = 2 Then
    
     sSql = sUpdate
     cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, GUARDA, SIEMPRE, Codigo)
     cmd.Execute
     
     Codigo = Val(Trim(TxtCodigo.Text))
     
  End If
  Call Actualizar

  DataGrid1.Enabled = True
 
  Call PObj(Me, True, True)

 
  TxtCodigo.Locked = True
  TxtNombre.SetFocus
 
  GRABAR = 1
 
  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)
 

 
End Sub

Private Sub CmdRevertir_Click()
    GRABAR = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    Call MoverCursor
    Call PObj(Me, True, True)
    DataGrid1.Enabled = True
    If Rs2.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
    TxtNombre.SetFocus

End Sub
Private Sub CmdSalir_Click()
    Unload Me
End Sub
Private Sub PosicionarControles()
  DataGrid1.Height = Me.Height - 600
  'FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 100
  FraOrdenar.Move FraBotones.Left, FraBotones.Top
  FraBuscar.Move FraBotones.Left, FraBotones.Top
 

      
End Sub
Private Sub sGrid()

 Call PGrid(Me, -1, 2)
 Call PGrid(Me, 1, 4300, "Nombre")
 
 If FraExpediente.Visible = True Or TConsulta.NOMBRE = "TipoExpediente" Then
    DataGrid1.Columns(3).Width = 0
 End If
 
 If FraEstado.Visible = True Or TConsulta.NOMBRE = "Estado" Then
    DataGrid1.Columns(3).Width = 0
    DataGrid1.Columns(4).Width = 0
 End If
 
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
    
  GRABAR = 1
  Call PObj(Me, True, True)
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)
  
  Call PTabla
  Call Actualizar

  
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub
Private Sub MoverCursor()

  If Rs2.State = adStateClosed Then Exit Sub
  If Rs2.EOF = True Or Rs2.BOF = True Then Exit Sub
  
  TxtCodigo.Text = "" & Rs2!Codigo
  
  TxtNombre.Text = "" & Rs2!NOMBRE
  
  TxtDetalle.Text = "" & Rs2!DETALLE
  
  If FraEstado.Visible = True Then
     
     If Not IsNull(Rs2!activo) Then
        If Rs2!activo = 1 Then
           OptGuarda(0).Value = True
          Else
           OptGuarda(1).Value = True
        End If
     End If
  
     If Not IsNull(Rs2!SIEMPRE) Then
        If Rs2!SIEMPRE = 1 Then
           OptDefault(0).Value = True
          Else
           OptDefault(1).Value = True
        End If
     End If
  
  End If

 If FraExpediente.Visible = True Then
     
     If Not IsNull(Rs2!EXPEDIENTE) Then
        If Rs2!EXPEDIENTE = 1 Then
           OptExpediente(0).Value = True
          Else
           OptExpediente(1).Value = True
        End If
     End If
     
  End If


End Sub

Private Sub Variables()
  Codigo = Val(Trim(TxtCodigo.Text))
  NOMBRE = UCase(Trim(TxtNombre.Text))
  DETALLE = UCase(Trim(TxtDetalle.Text))
  
  GUARDA = ""
  SIEMPRE = ""
  If FraExpediente.Visible = True Then
     If OptExpediente(0).Value = True Then
        GUARDA = "1"
     
      ElseIf OptExpediente(1).Value = True Then
      
        GUARDA = "0"
    
     
     End If
     
  End If
  
  If FraEstado.Visible = True Then
     If OptGuarda(0).Value = True Then
        GUARDA = 1
       ElseIf OptGuarda(1).Value = True Then
        GUARDA = 0
     End If
     If OptDefault(0).Value = True Then
        SIEMPRE = 1
       ElseIf OptDefault(1).Value = True Then
        SIEMPRE = 0
     End If
     
  End If
End Sub

 Private Sub PTabla()
  
  If TConsulta.NOMBRE = "Documento" Then
  
    sSelecionar = "SELECT TipoDocumento.codigo AS codigo, TipoDocumento.nombre AS nombre, " & _
    "TipoDocumento.abreviatura AS abreviatura FROM TipoDocumento " & _
    "WHERE TipoDocumento.codigo <> 0 ? ORDER BY TipoDocumento.nombre"
    
    sInsert = "INSERT INTO TipoDocumento (nombre,abreviatura) VALUES ('?','?') ? ? "
    sUpdate = "UPDATE TipoDocumento SET nombre = '?', abreviatura = '?' ? ? WHERE codigo = ?"
    sConfirma = "SELECT TOP 5 idtipo FROM Documento WHERE idtipo = '?'"
    sDelete = "DELETE FROM TipoDocumento WHERE CODIGO = ?"
    sBusca = " AND TipoDocumento.nombre LIKE '%?%' "
  
  
    Me.Caption = "Tipos de Documentos"
    
  ElseIf TConsulta.NOMBRE = "Cargo" Then
  
    sSelecionar = "SELECT Cargo.codigo AS codigo, Cargo.nombre AS nombre, " & _
    "Cargo.abreviatura AS abreviatura FROM Cargo " & _
    "WHERE Cargo.codigo <> 0 ? ORDER BY Cargo.nombre"
    
    sInsert = "INSERT INTO Cargo (nombre,abreviatura) VALUES ('?','?') ? ?  "
    sUpdate = "UPDATE Cargo SET nombre = '?', abreviatura = '?' ? ? WHERE codigo = ?"
    sConfirma = "SELECT Personal.idcargo " & _
    "FROM Personal  WHERE Personal.idcargo = '?' "
    sDelete = "DELETE FROM Cargo WHERE CODIGO = ?"
    sBusca = " AND Cargo.nombre LIKE '%?%' "
  
  
    Me.Caption = "Tipos de Cargos"
    
  ElseIf TConsulta.NOMBRE = "Materia" Then
  
    sSelecionar = "SELECT Materia.codigo AS codigo, Materia.nombre AS nombre, " & _
    "Materia.abreviatura AS abreviatura FROM TipoMateria " & _
    "WHERE Materia.codigo <> 0 ? ORDER BY Materia.nombre"
    
    sInsert = "INSERT INTO Materia (nombre,abreviatura) VALUES ('?','?') ? ? "
    sUpdate = "UPDATE Materia SET nombre = '?', abreviatura = '?' ? ? WHERE codigo = ? "
    sConfirma = "SELECT Expediente.idmateria " & _
    "FROM Expediente  WHERE Expediente.idmateria = '?' "
    sDelete = "DELETE FROM Materia WHERE CODIGO = ?"
    sBusca = " AND Materia.nombre LIKE '%?%' "
  
  
    Me.Caption = "Tipos de Materia"
     
  ElseIf TConsulta.NOMBRE = "Area" Then
  
    sSelecionar = "SELECT Area.codigo AS codigo, Area.nombre AS nombre, " & _
    "Area.abreviatura AS abreviatura FROM Area " & _
    "WHERE Area.codigo <> 0 ? ORDER BY Area.nombre"
    
    sInsert = "INSERT INTO Area (nombre,abreviatura) VALUES ('?','?') ? ? "
    sUpdate = "UPDATE Area SET nombre = '?', abreviatura = '?' ? ? WHERE codigo = ?"
    sConfirma = "SELECT idarea, idarea FROM Personal " & _
    "WHERE Personal.idarea = '?'"
    sDelete = "DELETE FROM Area WHERE CODIGO = ?"
    sBusca = " AND Area.nombre LIKE '%?%' "
  
    Me.Caption = "Areas de Trabajo"
    
ElseIf TConsulta.NOMBRE = "Estado" Then

    sSelecionar = "SELECT Estado.codigo AS codigo, Estado.nombre AS nombre, " & _
    "Estado.abreviatura AS abreviatura, Estado.activo AS activo, Estado.siempre AS siempre FROM Estado " & _
    "WHERE Estado.codigo <> 0 ? ORDER BY Estado.nombre"
    
    sInsert = "INSERT INTO Estado (nombre,abreviatura,activo,siempre) VALUES ('?','?','?','?') "
    sUpdate = "UPDATE Estado SET nombre = '?', abreviatura = '?', activo = '?', siempre = '?' WHERE codigo = ?"
    sConfirma = "SELECT idestado FROM Expediente WHERE idestado = '?'"
    sDelete = "DELETE FROM Estado WHERE CODIGO = ?"
    sBusca = " AND Estado.nombre LIKE '%?%' "
    
    FraEstado.Visible = True
    FraEstadoDefault.Visible = True
    
    Me.Caption = "Tipos de Estado de Documento"
    
  ElseIf TConsulta.NOMBRE = "Privilegio" Then
  
    sSelecionar = "SELECT Privilegio.codigo AS codigo, Privilegio.nombre AS nombre, " & _
    "Privilegio.abreviatura AS abreviatura FROM Privilegio " & _
    "WHERE Privilegio.codigo <> 0 ? ORDER BY Privilegio.nombre"
    
    sInsert = "INSERT INTO Privilegio (nombre,abreviatura) VALUES ('?','?') ? ? "
    sUpdate = "UPDATE Privilegio SET nombre = '?', abreviatura = '?' ? ? WHERE codigo = ?"
    sConfirma = "SELECT idprivilegio FROM Personal WHERE idprivilegio = '?'"
    sDelete = "DELETE FROM Privilegio WHERE CODIGO = ?"
    sBusca = " AND Privilegio.nombre LIKE '%?%' "
  
    Me.Caption = "Tipos de Privilegio"
    CmdMenu.Visible = True
    
  ElseIf TConsulta.NOMBRE = "Procedencia" Then
  
    sSelecionar = "SELECT Procedencia.codigo AS codigo, Procedencia.nombre AS nombre, " & _
    "Procedencia.abreviatura AS abreviatura FROM Procedencia " & _
    "WHERE Procedencia.codigo <> 0 ? ORDER BY Procedencia.nombre"
    
    sInsert = "INSERT INTO Procedencia (nombre,abreviatura) VALUES ('?','?') ? ? "
    sUpdate = "UPDATE Procedencia SET nombre = '?', abreviatura = '?' ? ? WHERE codigo = ?"
    sConfirma = "SELECT idprocedencia FROM Expediente WHERE idprocedencia = '?'"
    sDelete = "DELETE FROM Procedencia WHERE CODIGO = ?"
    sBusca = " AND Procedencia.nombre LIKE '%?%' "
  
    Me.Caption = "Procedencias"
    
  ElseIf TConsulta.NOMBRE = "TipoExpediente" Then
  
    sSelecionar = "SELECT TipoExpediente.codigo AS codigo, TipoExpediente.nombre AS nombre, " & _
    "TipoExpediente.abreviatura AS abreviatura, TipoExpediente.expediente AS expediente FROM TipoExpediente " & _
    "WHERE TipoExpediente.codigo <> 0 ? ORDER BY TipoExpediente.nombre"
    
    sInsert = "INSERT INTO TipoExpediente (nombre, abreviatura, expediente) VALUES ('?','?','?')  ? "
    sUpdate = "UPDATE TipoExpediente SET nombre = '?', abreviatura = '?', expediente = '?' ? WHERE codigo = ?"
    sConfirma = "SELECT idtipo FROM Expediente WHERE idtipo = '?'"
    sDelete = "DELETE FROM TipoExpediente WHERE CODIGO = ?"
    sBusca = " AND TipoExpediente.nombre LIKE '%?%' "
  
    FraExpediente.Visible = True
    Me.Caption = "Tipos de Expedientes"
    
  End If
  
  
  
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If GRABAR = 2 Then
     Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
     If Resp = vbYes Then
        If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGraba_Click
       ElseIf Resp = vbCancel Then
        Cancel = True
        Exit Sub
     End If
  End If
  If Rs2.State = adStateOpen Then Rs2.Close
  
  If TConsulta.NOMBRE = "Area" Or TConsulta.NOMBRE = "Materia" Then
     Call BasOperaciones.PCreaTabla(True, True)
    ElseIf TConsulta.NOMBRE = "Estado" Or TConsulta.NOMBRE = "TipoExpediente" Then
     Call PEstadoDefault
  End If
  
End Sub

Private Sub Form_Resize()
  Call PosicionarControles
End Sub

Private Sub OptB_Click(Index As Integer)
    TxtBuscar.SetFocus
End Sub

Private Sub OptO_Click(Index As Integer)
  If OptO(0).Value = True Then Campo = "codigo"
  If OptO(1).Value = True Then Campo = "nombre"
  Rs2.Sort = Campo
  FraBotones.Visible = True
  FraOrdenar.Visible = False
  For i = 0 To OptO.Count - 1
      OptO(i).Value = False
  Next i
End Sub



Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)

  If KeyCode = 13 Then
     'rs2.Filter = adFilterNone
     If Trim(TxtBuscar.Text) = "" Then Exit Sub
         
     Dim sLugar As String
     If OptB(0).Value = True Then Criterio = sBusca
     Criterio = SQLParams(Criterio, Trim(TxtBuscar.Text))
          
     Call Actualizar(Criterio)
                      
     FraBuscar.Visible = False
     FraBotones.Visible = True

     Call BotonesMantenimiento(True)
              
     If Rs2.RecordCount = 0 Then
        mnuMensaje.Caption = "No se encontraron coincidencias": PopupMenu Mensaje:
        Call BotonesMantenimiento(False)
     End If
     
     TxtBuscar.Text = ""
     
  End If
  
End Sub



