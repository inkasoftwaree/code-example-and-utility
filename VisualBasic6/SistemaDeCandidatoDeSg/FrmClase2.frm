VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmClase 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Clases"
   ClientHeight    =   5625
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8910
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmClase2.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   8910
   StartUpPosition =   2  'CenterScreen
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
      Left            =   75
      TabIndex        =   21
      Top             =   4650
      Width           =   4305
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
         Picture         =   "FrmClase2.frx":261A
         Style           =   1  'Graphical
         TabIndex        =   28
         ToolTipText     =   "Seleccionar Ubicacion"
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
         Picture         =   "FrmClase2.frx":32E4
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Buscar Registro"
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
         Picture         =   "FrmClase2.frx":4546
         Style           =   1  'Graphical
         TabIndex        =   26
         ToolTipText     =   "Revertir Operacion"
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
         Picture         =   "FrmClase2.frx":57A8
         Style           =   1  'Graphical
         TabIndex        =   25
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar Registro"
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
         Picture         =   "FrmClase2.frx":6A0A
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Salir del Formulario"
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
         Picture         =   "FrmClase2.frx":76D4
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Grabar"
         Top             =   60
         Width           =   600
      End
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
         Picture         =   "FrmClase2.frx":7C96
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Editar Cabecera del Expediente"
         Top             =   60
         Width           =   600
      End
   End
   Begin VB.ListBox LstLista 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   780
      ItemData        =   "FrmClase2.frx":8960
      Left            =   105
      List            =   "FrmClase2.frx":896D
      Style           =   1  'Checkbox
      TabIndex        =   20
      Top             =   2325
      Visible         =   0   'False
      Width           =   2715
   End
   Begin VB.TextBox TxtDetalle 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   75
      MaxLength       =   200
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   1050
      Width           =   4245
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
      Picture         =   "FrmClase2.frx":8992
      Style           =   1  'Graphical
      TabIndex        =   19
      TabStop         =   0   'False
      ToolTipText     =   "Ultimo Registro Registro"
      Top             =   4050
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
      Picture         =   "FrmClase2.frx":90DC
      Style           =   1  'Graphical
      TabIndex        =   18
      TabStop         =   0   'False
      ToolTipText     =   "Siguiente Registro"
      Top             =   4050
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
      Picture         =   "FrmClase2.frx":984C
      Style           =   1  'Graphical
      TabIndex        =   17
      TabStop         =   0   'False
      ToolTipText     =   "Anterior Registros"
      Top             =   4050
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
      Index           =   0
      Left            =   2325
      Picture         =   "FrmClase2.frx":9FC4
      Style           =   1  'Graphical
      TabIndex        =   16
      TabStop         =   0   'False
      ToolTipText     =   "Primer Registros"
      Top             =   4050
      Width           =   450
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
      Left            =   90
      TabIndex        =   13
      Top             =   5700
      Visible         =   0   'False
      Width           =   4335
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   0
         Left            =   150
         TabIndex        =   15
         Top             =   75
         Visible         =   0   'False
         Width           =   1260
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "No&mbre"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   150
         TabIndex        =   14
         Top             =   300
         Width           =   1260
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
      Left            =   90
      TabIndex        =   9
      Top             =   6675
      Visible         =   0   'False
      Width           =   4335
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1500
         TabIndex        =   12
         Top             =   300
         Width           =   1815
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "No&mbre"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   75
         TabIndex        =   11
         Top             =   375
         Value           =   -1  'True
         Width           =   1320
      End
      Begin VB.CommandButton CmdCancelar 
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
         Left            =   3675
         Picture         =   "FrmClase2.frx":A715
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Revertir Operacion"
         Top             =   75
         Width           =   550
      End
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   2550
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   75
      Width           =   870
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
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
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   375
      Width           =   4305
   End
   Begin VB.OptionButton OptLe 
      BackColor       =   &H00000000&
      Caption         =   "DNI/LE O&PCIONAL"
      BeginProperty Font 
         Name            =   "Verdana"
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
      TabIndex        =   5
      Top             =   1935
      Visible         =   0   'False
      Width           =   2565
   End
   Begin VB.OptionButton OptLe 
      BackColor       =   &H00000000&
      Caption         =   "DNI/LE &OBLIGATORIO"
      BeginProperty Font 
         Name            =   "Verdana"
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
      TabIndex        =   4
      Top             =   1710
      Value           =   -1  'True
      Visible         =   0   'False
      Width           =   2790
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmClase2.frx":B977
      Height          =   5460
      Left            =   4500
      TabIndex        =   7
      Top             =   75
      Width           =   4350
      _ExtentX        =   7673
      _ExtentY        =   9631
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
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&NOMBRE"
      BeginProperty Font 
         Name            =   "Verdana"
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
      TabIndex        =   0
      Top             =   75
      Width           =   810
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Codigo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1650
      TabIndex        =   8
      Top             =   75
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "DETALLE"
      BeginProperty Font 
         Name            =   "Verdana"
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
      TabIndex        =   2
      Top             =   810
      Width           =   855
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
Private CODIGO As Integer, NOMBRE As String, DETALLE As String, LUGAR As String * 1
Private LE As String * 1, SARRAY As String
Private Criterio As String
Private REGIONAL As String * 1, PROVINCIAL As String * 1, DISTRITAL As String * 1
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
  
  If Rs1.State = adStateOpen Then Rs1.Close
  If Glo.Consulta = "TipoEstadoCandidato" Then
    sSql = "SELECT TOP 50 Clase.codigo AS codigo, Clase.nombre AS nombre, " & _
    "Clase.detalle AS detalle, Clase.le as le FROM Clase Where Clase.codigo <> '0'  ? ORDER BY Clase.nombre"
    Rs1.Source = SQLParams(sSql, sCriterio)
   ElseIf Glo.Consulta = "TipoEstadoCandidatoElecto" Then
    sSql = "SELECT TOP 50 TipoEstadoElecto.codigo AS codigo, TipoEstadoElecto.nombre AS nombre, " & _
    "TipoEstadoElecto.detalle AS detalle, TipoEstadoElecto.le as le FROM TipoEstadoElecto Where TipoEstadoElecto.codigo <> '0'  ? ORDER BY TipoEstadoElecto.nombre"
    Rs1.Source = SQLParams(sSql, sCriterio)
   ElseIf Glo.Consulta = "TipoCandidato" Then
    sSql = "SELECT TOP 50 TipoCandidato.codigo AS codigo, TipoCandidato.nombre AS nombre, " & _
    "TipoCandidato.detalle AS detalle, TipoCandidato.regional AS regional, " & _
    "TipoCandidato.provincial AS provincial, TipoCandidato.distrital AS distrital FROM TipoCandidato " & _
    "WHERE TipoCandidato.codigo <> '0'  ? ORDER BY TipoCandidato.nombre"
    Rs1.Source = SQLParams(sSql, sCriterio)
   ElseIf Glo.Consulta = "TipoPersonero" Then
    sSql = "SELECT TOP 50 TipoPersonero.codigo AS codigo, TipoPersonero.nombre AS nombre, " & _
    "TipoPersonero.detalle AS detalle FROM TipoPersonero " & _
    "WHERE TipoPersonero.codigo <> '0'  ? ORDER BY TipoPersonero.nombre"
    Rs1.Source = SQLParams(sSql, sCriterio)
   ElseIf Glo.Consulta = "TipoIntegranteJurado" Then
    sSql = "SELECT TOP 50 TipoIntegranteJurado.codigo AS codigo, TipoIntegranteJurado.nombre AS nombre, " & _
    "TipoIntegranteJurado.detalle AS detalle FROM TipoIntegranteJurado " & _
    "WHERE TipoIntegranteJurado.codigo <> '0'  ? ORDER BY TipoIntegranteJurado.nombre"
    Rs1.Source = SQLParams(sSql, sCriterio)
   ElseIf Glo.Consulta = "TipoProceso" Then
    sSql = "SELECT TOP 50 TipoProceso.codigo AS codigo, TipoProceso.nombre AS nombre, " & _
    "TipoProceso.detalle AS detalle FROM TipoProceso " & _
    "WHERE TipoProceso.codigo <> '0'  ? ORDER BY TipoProceso.nombre"
    Rs1.Source = SQLParams(sSql, sCriterio)
  End If
  
  Rs1.Open
  Set DataGrid1.DataSource = Rs1
  Call sGrid
  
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

Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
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
  
     CODIGO = 0 & Rs1!CODIGO

     If RsC.State = adStateOpen Then RsC.Close
     
     If Glo.Consulta = "TipoEstadoCandidato" Then
        sSql = "SELECT TOP 10 Candidato.idestado FROM Candidato " & _
        "WHERE Candidato.idestado = '?'"
        RsC.Source = SQLParams(sSql, CODIGO)
      ElseIf Glo.Consulta = "TipoEstadoCandidatoElecto" Then
        sSql = "SELECT TOP 10 Candidato.idestadoelecto FROM Candidato " & _
        "WHERE Candidato.idestadoElecto = '?'"
        RsC.Source = SQLParams(sSql, CODIGO)
       ElseIf Glo.Consulta = "TipoCandidato" Then
        sSql = "SELECT TOP 10 Candidato.idtipo FROM Candidato " & _
        "WHERE Candidato.idtipo = '?'"
        RsC.Source = SQLParams(sSql, CODIGO)
       ElseIf Glo.Consulta = "TipoPersonero" Then
        sSql = "SELECT TOP 10 Personero.idtipo FROM Personero " & _
        "WHERE Personero.idtipo = '?'"
        RsC.Source = SQLParams(sSql, CODIGO)
       ElseIf Glo.Consulta = "TipoIntegranteJurado" Then
        sSql = "SELECT TOP 10 IntegranteJurado.idtipo FROM IntegranteJurado " & _
        "WHERE IntegranteJurado.idtipo = '?'"
        RsC.Source = SQLParams(sSql, CODIGO)
       ElseIf Glo.Consulta = "TipoProceso" Then
        sSql = "SELECT TOP 10 Lista.idproceso FROM Lista " & _
        "WHERE Lista.idproceso = '?'"
        RsC.Source = SQLParams(sSql, CODIGO)
     End If
     
     RsC.Open
     
     
     If RsC.RecordCount > 0 Then
        MsgBox ("No se puede eliminar, esta enlazado")
        RsC.Close: Exit Sub
     End If
     RsC.Close
  
     If Glo.Consulta = "TipoEstadoCandidato" Then
  
        sSql = "DELETE FROM Clase WHERE CODIGO = ?"
        cmd.CommandText = SQLParams(sSql, CODIGO)
        cmd.Execute
        
      ElseIf Glo.Consulta = "TipoEstadoCandidatoElecto" Then
  
        sSql = "DELETE FROM TipoEstadoElecto WHERE CODIGO = ?"
        cmd.CommandText = SQLParams(sSql, CODIGO)
        cmd.Execute
        
      ElseIf Glo.Consulta = "TipoCandidato" Then
  
        sSql = "DELETE FROM TipoCandidato WHERE CODIGO = ?"
        cmd.CommandText = SQLParams(sSql, CODIGO)
        cmd.Execute

      ElseIf Glo.Consulta = "TipoPersonero" Then
  
        sSql = "DELETE FROM TipoPersonero WHERE CODIGO = ?"
        cmd.CommandText = SQLParams(sSql, CODIGO)
        cmd.Execute

      ElseIf Glo.Consulta = "TipoIntegranteJurado" Then
  
        sSql = "DELETE FROM TipoIntegranteJurado WHERE CODIGO = ?"
        cmd.CommandText = SQLParams(sSql, CODIGO)
        cmd.Execute
        
      ElseIf Glo.Consulta = "TipoProceso" Then
  
        sSql = "DELETE FROM TipoProceso WHERE CODIGO = ?"
        cmd.CommandText = SQLParams(sSql, CODIGO)
        cmd.Execute
        
     End If
     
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
     If Glo.Consulta = "TipoEstadoCandidato" Then
        sSql = "INSERT INTO Clase (nombre,detalle,le) VALUES ('?','?','?')"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, LE)
        cmd.Execute
      ElseIf Glo.Consulta = "TipoEstadoCandidatoElecto" Then
        sSql = "INSERT INTO TipoEstadoElecto (nombre,detalle,le) VALUES ('?','?','?')"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, LE)
        cmd.Execute
      ElseIf Glo.Consulta = "TipoCandidato" Then
        sSql = "INSERT INTO TipoCandidato (nombre, detalle, regional, provincial, " & _
        "distrital ) VALUES ('?','?','?','?','?')"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, REGIONAL, PROVINCIAL, DISTRITAL)
        cmd.Execute
      ElseIf Glo.Consulta = "TipoPersonero" Then
        sSql = "INSERT INTO TipoPersonero (nombre, detalle) VALUES ('?','?')"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE)
        cmd.Execute
      ElseIf Glo.Consulta = "TipoIntegranteJurado" Then
        sSql = "INSERT INTO TipoIntegranteJurado (nombre, detalle) VALUES ('?','?')"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE)
        cmd.Execute
      ElseIf Glo.Consulta = "TipoProceso" Then
        sSql = "INSERT INTO TipoProceso (nombre, detalle) VALUES ('?','?')"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE)
        cmd.Execute
     End If
    ElseIf Grabar = 2 Then
     If Glo.Consulta = "TipoEstadoCandidato" Then
        sSql = "UPDATE Clase SET nombre = '?', detalle = '?', le = '?' WHERE codigo = ?"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, LE, CODIGO)
        cmd.Execute
      ElseIf Glo.Consulta = "TipoEstadoCandidatoElecto" Then
        sSql = "UPDATE TipoEstadoElecto SET nombre = '?', detalle = '?', le = '?' WHERE codigo = ?"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, LE, CODIGO)
        cmd.Execute
       ElseIf Glo.Consulta = "TipoCandidato" Then
        sSql = "UPDATE TipoCandidato SET nombre = '?', detalle = '?', " & _
        "regional = '?', provincial = '?', distrital = '?' WHERE codigo = ?"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, REGIONAL, PROVINCIAL, DISTRITAL, CODIGO)
        cmd.Execute
       ElseIf Glo.Consulta = "TipoPersonero" Then
        sSql = "UPDATE TipoPersonero SET nombre = '?', detalle = '?' WHERE codigo = ?"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, CODIGO)
        cmd.Execute
       ElseIf Glo.Consulta = "TipoIntegranteJurado" Then
        sSql = "UPDATE TipoIntegranteJurado SET nombre = '?', detalle = '?' WHERE codigo = ?"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, CODIGO)
        cmd.Execute
       ElseIf Glo.Consulta = "TipoProceso" Then
        sSql = "UPDATE TipoProceso SET nombre = '?', detalle = '?' WHERE codigo = ?"
        cmd.CommandText = SQLParams(sSql, NOMBRE, DETALLE, CODIGO)
        cmd.Execute
     End If
       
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
Private Sub PosicionarControles()
  DataGrid1.Height = Me.Height - 500
  'FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 100
  FraBuscar.Move FraBotones.Left, FraBotones.Top
  FraOrdenar.Move FraBotones.Left, FraBotones.Top
 

      
End Sub
Private Sub sGrid()
  If Glo.Consulta = "TipoEstadoCandidato" Or Glo.Consulta = "TipoEstadoCandidatoElecto" Then
     Call PGrid(Me, -1, 3)
     
    ElseIf Glo.Consulta = "TipoCandidato" Then
     Call PGrid(Me, -1, 5)
        
    ElseIf Glo.Consulta = "TipoPersonero" Or _
     Glo.Consulta = "TipoIntegranteJurado" Or _
     Glo.Consulta = "TipoLista" Or _
     Glo.Consulta = "TipoProceso" Then
     
     Call PGrid(Me, -1, 2)
     
  End If
  Call PGrid(Me, 1, 3800, "Nombre")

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
  
  If Glo.Consulta = "TipoEstadoCandidato" Or _
  Glo.Consulta = "TipoEstadoCandidatoElecto" Then
     Me.Caption = "Tipo de Estado de Candidatos"
     OptLe(0).Visible = True
     OptLe(1).Visible = True
    ElseIf Glo.Consulta = "TipoCandidato" Then
     LstLista.Visible = True
     Me.Caption = "Tipo de Candidato"
    ElseIf Glo.Consulta = "TipoPersonero" Then
     Me.Caption = "Tipo de Personero"
    ElseIf Glo.Consulta = "TipoIntegranteJurado" Then
     Me.Caption = "Tipo de Integrante del Jurado"
    ElseIf Glo.Consulta = "TipoProceso" Then
     Me.Caption = "Tipo de Proceso"
  End If
  

  
  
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
  
  TxtDetalle.Text = "" & Rs1!DETALLE

  If Glo.Consulta = "TipoEstadoCandidato" Or Glo.Consulta = "TipoEstadoCandidatoElecto" Then
     If Not IsNull(Rs1!LE) Then
        If Val(Rs1!LE) = 1 Then OptLe(0).Value = True
        If Val(Rs1!LE) = 0 Then OptLe(1).Value = True
     End If
  End If
  
  If Glo.Consulta = "TipoCandidato" Then
     If Val(Rs1!REGIONAL) = 1 Then LstLista.Selected(0) = True Else: LstLista.Selected(0) = False
     If Val(Rs1!PROVINCIAL) = 1 Then LstLista.Selected(1) = True Else: LstLista.Selected(1) = False
     If Val(Rs1!DISTRITAL) = 1 Then LstLista.Selected(2) = True Else: LstLista.Selected(2) = False
  End If
  
End Sub

Private Sub Variables()

  CODIGO = Val(Trim(TxtCodigo.Text))
  NOMBRE = UCase(Trim(TxtNombre.Text))
  DETALLE = UCase(Trim(TxtDetalle.Text))
  LE = IIf(OptLe(0).Value = True, "1", "0")
  
  REGIONAL = "0"
  PROVINCIAL = "0"
  DISTRITAL = "0"
  
  If LstLista.Selected(0) = True Then REGIONAL = "1" Else: REGIONAL = "0"
  If LstLista.Selected(1) = True Then PROVINCIAL = "1" Else: PROVINCIAL = "0"
  If LstLista.Selected(2) = True Then DISTRITAL = "1" Else: DISTRITAL = "0"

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

Private Sub Form_Resize()
  Call PosicionarControles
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


