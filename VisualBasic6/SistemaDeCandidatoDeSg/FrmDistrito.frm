VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmDistrito 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Distritos"
   ClientHeight    =   6855
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9705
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
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6855
   ScaleWidth      =   9705
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdJurado 
      Appearance      =   0  'Flat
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
      Height          =   360
      Left            =   4050
      MaskColor       =   &H00000000&
      Picture         =   "FrmDistrito.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   23
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   300
      Width           =   105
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
      TabIndex        =   16
      Top             =   3750
      Width           =   7000
      Begin VB.CommandButton CmdGrabar 
         Appearance      =   0  'Flat
         Caption         =   "&Graba"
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
         Left            =   75
         Picture         =   "FrmDistrito.frx":014A
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Grabar registro"
         Top             =   75
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.CommandButton CmdEditar 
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
         Left            =   750
         Picture         =   "FrmDistrito.frx":13AC
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Editar Cabecera del Expediente"
         Top             =   75
         Visible         =   0   'False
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
         Left            =   2100
         Picture         =   "FrmDistrito.frx":1C76
         Style           =   1  'Graphical
         TabIndex        =   28
         Tag             =   "Dato"
         ToolTipText     =   "Buscar registro"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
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
         Left            =   1425
         Picture         =   "FrmDistrito.frx":2940
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Cancelar operacion"
         Top             =   75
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
         Height          =   800
         Left            =   6375
         Picture         =   "FrmDistrito.frx":3BA2
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   550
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
         Left            =   5475
         Picture         =   "FrmDistrito.frx":486C
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         ToolTipText     =   "Ultimo Registro Registro"
         Top             =   300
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
         Left            =   4950
         Picture         =   "FrmDistrito.frx":4FB6
         Style           =   1  'Graphical
         TabIndex        =   19
         TabStop         =   0   'False
         ToolTipText     =   "Siguiente Registro"
         Top             =   300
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
         Left            =   4425
         Picture         =   "FrmDistrito.frx":5726
         Style           =   1  'Graphical
         TabIndex        =   18
         TabStop         =   0   'False
         ToolTipText     =   "Anterior Registros"
         Top             =   300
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
         Left            =   3900
         Picture         =   "FrmDistrito.frx":5E9E
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         ToolTipText     =   "Primer Registros"
         Top             =   300
         Width           =   450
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
      Height          =   930
      Left            =   75
      TabIndex        =   7
      Top             =   5700
      Visible         =   0   'False
      Width           =   7000
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "No&mbre"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   3
         Left            =   1350
         TabIndex        =   14
         Top             =   75
         Width           =   1260
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "Pro&vincia"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   75
         TabIndex        =   12
         Top             =   600
         Width           =   1785
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Region"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   75
         TabIndex        =   9
         Top             =   300
         Width           =   1260
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "C&odigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   180
         Index           =   0
         Left            =   75
         TabIndex        =   8
         Top             =   75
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
      Height          =   930
      Left            =   75
      TabIndex        =   3
      Top             =   4725
      Visible         =   0   'False
      Width           =   7000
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
         Left            =   6375
         Picture         =   "FrmDistrito.frx":65EF
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Cancelar operacion"
         Top             =   75
         Width           =   550
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Distrito"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   3
         Left            =   1575
         TabIndex        =   15
         Top             =   75
         Value           =   -1  'True
         Width           =   1275
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "Pro&vincia"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   75
         TabIndex        =   13
         Top             =   600
         Width           =   1485
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Ubigeo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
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
         TabIndex        =   6
         Top             =   75
         Width           =   1425
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Region"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   75
         TabIndex        =   5
         Top             =   300
         Width           =   1275
      End
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   1575
         MaxLength       =   50
         TabIndex        =   4
         Top             =   375
         Width           =   4710
      End
   End
   Begin VB.TextBox TxtCodigo 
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
      Left            =   75
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   300
      Width           =   810
   End
   Begin VB.TextBox TxtNombre 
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
      Left            =   1005
      MaxLength       =   150
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   300
      Width           =   2955
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   2940
      Left            =   75
      TabIndex        =   10
      Top             =   750
      Width           =   9540
      _ExtentX        =   16828
      _ExtentY        =   5186
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   14220028
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   21
      TabAction       =   2
      RowDividerStyle =   1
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
         MarqueeStyle    =   2
         SizeMode        =   1
         ScrollGroup     =   2
         Size            =   340
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&Jurado"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4050
      TabIndex        =   26
      Top             =   0
      Width           =   645
   End
   Begin VB.Label LblIDJurado 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDRegion"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   5025
      TabIndex        =   25
      Tag             =   "Dato"
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label LblJurado 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   360
      Left            =   4125
      TabIndex        =   24
      Tag             =   "Dato"
      Top             =   300
      Width           =   2955
   End
   Begin VB.Label LblEtiqueta 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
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
      Height          =   240
      Left            =   1005
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
   Begin VB.Label LblDato 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Codigo"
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
      Height          =   240
      Index           =   0
      Left            =   75
      TabIndex        =   11
      Top             =   0
      Width           =   660
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmDistrito"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Criterio As String
Private CODIGO As Double, IDREGION As Double, IDPROVINCIA As Double, NOMBRE As String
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

Private Sub CmdEditar_Click()
  Grabar = 2
  Call MoverCursor
  DataGrid1.Enabled = False
  TxtCodigo.Locked = True
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  CmdEditar.Enabled = False
  TxtNombre.SetFocus

End Sub







Private Sub CmdGrabar_Click()
  
  Call Variables
   If Grabar = 2 Then
     sSql = "UPDATE Distrito SET idregion = '?', idprovincia = '?', nombre = '?' " & _
     "WHERE codigo = ?"
     Cmd.CommandText = SQLParams(sSql, IDREGION, IDPROVINCIA, NOMBRE, CODIGO)
     Cmd.Execute
    End If
    
  Call Actualizar(Criterio)

  DataGrid1.Enabled = True
 
  Call PObj(Me, Blanquea)

 
  TxtCodigo.Locked = True
  TxtNombre.SetFocus
 
  Grabar = 1
 
  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)
 

End Sub

Private Sub CmdJurado_Click()
 If Rs2.EOF = True Or Rs2.BOF = True Then Exit Sub
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Jurado"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     PEjecuta SQLParams("UPDATE Ubigeo SET idjurado = '?' WHERE ubigeo = '?'", TConsulta.ID, Rs2!UBIGEO)
     Call Actualizar(Criterio)
  End If
End Sub

Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  On Error Resume Next
     Select Case Index
            Case 0: If Rs2.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs2.MoveFirst
            Case 1: Rs2.Move -1
                    If Rs2.BOF = True Then Rs2.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 2: Rs2.Move 1
                    If Rs2.EOF = True Then Rs2.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 3: If Rs2.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs2.MoveLast
     End Select
  On Error GoTo 0
End Sub







Private Sub CmdRevertir_Click()
    Grabar = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    Call PObj(Me, Blanquea)
    DataGrid1.Enabled = True
    If Rs2.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
End Sub
Private Sub CmdSalir_Click()
  Unload Me
End Sub





Private Sub Form_Initialize()
Me.Picture = FrmRegion.Picture
  If TxtNombre.Visible = True Then TxtNombre.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
  Grabar = 1
  Call PObj(Me, Ambos, True)
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)

  Call Actualizar(Criterio)
  Criterio = ""
  Me.Height = 5200
  Me.Width = 9800

End Sub
Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEditar.Enabled = Estado
  CmdBuscar.Enabled = Estado

  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  
  If Grabar = 2 Then
     CmdBuscar.Enabled = False
   Else
     CmdBuscar.Enabled = True
  End If
  
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub
Private Sub Actualizar(Optional sCriterio As String = "")
  If Rs2.State = adStateOpen Then Rs2.Close
  sSql = "SELECT Ubigeo.ubigeo AS Ubigeo, Ubigeo.region AS Region, " & _
  "Ubigeo.provincia AS Provincia, Ubigeo.distrito AS Distrito, Jurados.nombre AS Jurado, " & _
  "Ubigeo.ubiregion AS idregion, Ubigeo.ubiprovincia AS idprovincia, Ubigeo.ubidistrito AS iddistrito " & _
  "FROM Ubigeo LEFT JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
  "WHERE ubidistrito > 0  ? ORDER BY Jurados.nombre "
  Rs2.Source = SQLParams(sSql, sCriterio)
  Rs2.Open
  Set DataGrid1.DataSource = Rs2
  Call sGrid
End Sub

Private Sub sGrid()
  DataGrid1.Columns(0).Width = 1000
  DataGrid1.Columns(1).Width = 1700
  DataGrid1.Columns(2).Width = 1800
  DataGrid1.Columns(3).Width = 1800
  DataGrid1.Columns(4).Width = 2000
  
  DataGrid1.Columns(5).Width = 0
  DataGrid1.Columns(6).Width = 0
  DataGrid1.Columns(7).Width = 0
  
  
End Sub

Private Sub Variables()
  'CODIGO = Val(Trim(TxtCodigo.Text))
  'IDREGION = Val(Trim(LblIDRegion.Caption))
  'IDPROVINCIA = Val(Trim(LblIDProvincia.Caption))
  'NOMBRE = PCaracter(Trim(TxtNombre.Text))
End Sub

Private Sub MoverCursor()
  If Rs2.EOF = True Or Rs2.BOF = True Then Exit Sub
    ' TxtCodigo.Text = "" & Rs2(0)
    ' LblIDRegion.Caption = "" & Rs2!IDREGION
     'LblRegion.Caption = "" & Rs2!REGION
     'LblIDProvincia.Caption = "" & Rs2!IDPROVINCIA
     'LblProvincia.Caption = "" & Rs2!PROVINCIA
     'TxtNombre.Text = "" & Rs2!NOMBRE
End Sub
Private Sub PosicionarControles()

  DataGrid1.Move 100, 850, Me.Width - 300, Me.Height - 2350
  FraBotones.Move 100, DataGrid1.Top + DataGrid1.Height + 100, DataGrid1.Width
  FraOrdenar.Move FraBotones.Left, FraBotones.Top, DataGrid1.Width
  FraBuscar.Move FraBotones.Left, FraBotones.Top, DataGrid1.Width
  CmdSalir.Move FraBotones.Width - CmdSalir.Width - 50
      
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If Grabar = 2 Then
     Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
     If Resp = vbYes Then
        If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGrabar_Click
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



Private Sub LblJurado_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If Button = 1 Then
       CmdJurado_Click
     ElseIf Button = 2 Then
       LblIdJurado.Caption = 0
       LblJurado.Caption = ""
    End If
End Sub

Private Sub OptB_Click(Index As Integer)
  TxtBuscar.SetFocus
End Sub

Private Sub OptO_Click(Index As Integer)

  If OptO(0).Value = True Then Campo = "codigo"
  If OptO(1).Value = True Then Campo = "region"
  If OptO(2).Value = True Then Campo = "provincia"
  If OptO(3).Value = True Then Campo = "nombre"
  
  Rs2.Sort = Campo
  
  FraBotones.Visible = True
  FraOrdenar.Visible = False
  OptO(0).Value = False
  OptO(1).Value = False
  OptO(2).Value = False

End Sub


Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then
     If OptB(0).Value = True Then Criterio = " AND Ubigeo.ubigeo = '" & Trim(TxtBuscar.Text) & "%' "
     If OptB(1).Value = True Then Criterio = " AND Ubigeo.region LIKE  '" & TxtBuscar.Text & "%' "
     If OptB(2).Value = True Then Criterio = " AND Ubigeo.provincia LIKE  '" & TxtBuscar.Text & "%' "
     If OptB(3).Value = True Then Criterio = " AND Ubigeo.distrito LIKE  '" & TxtBuscar.Text & "%' "
     Call Actualizar(Criterio)
     
     FraBuscar.Visible = False: FraBotones.Visible = True
     Call BotonesMantenimiento(True)
     If Rs2.RecordCount = 0 Then
        MnuMensaje.Caption = "No se encontraron coincidencias"
        PopupMenu Mensaje, , Me.Width, 0
        Call BotonesMantenimiento(False)
        CmdBuscar.Enabled = True
     End If

     TxtBuscar.Text = ""
     If Err Then MnuMensaje.Caption = "Error al introducir datos": PopupMenu Mensaje:

    
  End If
End Sub


