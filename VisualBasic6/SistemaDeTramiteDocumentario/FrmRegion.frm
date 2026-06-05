VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmRegion 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Regiones"
   ClientHeight    =   8040
   ClientLeft      =   2325
   ClientTop       =   3225
   ClientWidth     =   11235
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRegion.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   Moveable        =   0   'False
   Picture         =   "FrmRegion.frx":261A
   ScaleHeight     =   8040
   ScaleWidth      =   11235
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSINO 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Caption         =   "SI"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   9300
      Picture         =   "FrmRegion.frx":4C34
      Style           =   1  'Graphical
      TabIndex        =   25
      ToolTipText     =   "RECIBIDO <SI/NO>"
      Top             =   1740
      Width           =   550
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   855
      MaxLength       =   150
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   375
      Width           =   3330
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   5100
      TabIndex        =   13
      Tag             =   "Dato"
      Top             =   300
      Width           =   810
   End
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      Height          =   930
      Left            =   225
      TabIndex        =   12
      Top             =   3900
      Width           =   7000
      Begin VB.CommandButton CmdSalir 
         Appearance      =   0  'Flat
         Caption         =   "&Sale"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   6375
         Picture         =   "FrmRegion.frx":58FE
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   0
         Left            =   3900
         Picture         =   "FrmRegion.frx":61C8
         Style           =   1  'Graphical
         TabIndex        =   23
         TabStop         =   0   'False
         ToolTipText     =   "Primer Registros"
         Top             =   300
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   1
         Left            =   4425
         Picture         =   "FrmRegion.frx":6919
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         ToolTipText     =   "Anterior Registros"
         Top             =   300
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   2
         Left            =   4950
         Picture         =   "FrmRegion.frx":7091
         Style           =   1  'Graphical
         TabIndex        =   21
         TabStop         =   0   'False
         ToolTipText     =   "Siguiente Registro"
         Top             =   300
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   3
         Left            =   5475
         Picture         =   "FrmRegion.frx":7801
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         ToolTipText     =   "Ultimo Registro Registro"
         Top             =   300
         Width           =   450
      End
      Begin VB.CommandButton CmdBuscar 
         Appearance      =   0  'Flat
         Caption         =   "&Busca"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   3075
         Picture         =   "FrmRegion.frx":7F4B
         Style           =   1  'Graphical
         TabIndex        =   7
         Tag             =   "Dato"
         ToolTipText     =   "Buscar registro"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdOrdenar 
         Appearance      =   0  'Flat
         Caption         =   "&Orden"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   1875
         Picture         =   "FrmRegion.frx":8815
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Buscar registro"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdGrabar 
         Appearance      =   0  'Flat
         Caption         =   "&Graba"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   75
         Picture         =   "FrmRegion.frx":9A77
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Grabar registro"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   1275
         Picture         =   "FrmRegion.frx":ACD9
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Cancelar operacion"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdEditar 
         Appearance      =   0  'Flat
         Caption         =   "E&dita"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   675
         Picture         =   "FrmRegion.frx":BF3B
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Editar registro"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdEliminar 
         Appearance      =   0  'Flat
         Caption         =   "D&elete"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   2475
         Picture         =   "FrmRegion.frx":C805
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar registro"
         Top             =   75
         Width           =   550
      End
   End
   Begin VB.Frame FraBuscar 
      BackColor       =   &H00000000&
      Height          =   930
      Left            =   225
      TabIndex        =   8
      Top             =   4875
      Visible         =   0   'False
      Width           =   7000
      Begin VB.CommandButton CmdCancelar 
         Appearance      =   0  'Flat
         Caption         =   "&Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   6375
         Picture         =   "FrmRegion.frx":DA67
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Cancelar"
         Top             =   75
         Width           =   550
      End
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   1725
         MaxLength       =   50
         TabIndex        =   18
         Top             =   375
         Width           =   4485
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "No&mbre"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   150
         TabIndex        =   17
         Top             =   450
         Value           =   -1  'True
         Width           =   1275
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "C&odigo"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   150
         TabIndex        =   16
         Top             =   150
         Width           =   1425
      End
   End
   Begin VB.Frame FraOrdenar 
      BackColor       =   &H00000000&
      Height          =   930
      Left            =   225
      TabIndex        =   9
      Top             =   5850
      Visible         =   0   'False
      Width           =   7000
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "C&odigo"
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Index           =   0
         Left            =   225
         TabIndex        =   11
         Top             =   150
         Width           =   1260
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "No&mbre"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   210
         TabIndex        =   10
         Top             =   525
         Width           =   1260
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   2940
      Left            =   150
      TabIndex        =   15
      Top             =   900
      Width           =   6990
      _ExtentX        =   12330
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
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
   Begin VB.Label LblDato 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Codigo"
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Index           =   0
      Left            =   4275
      TabIndex        =   14
      Top             =   450
      Width           =   780
   End
   Begin VB.Label LblEtiqueta 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   855
      TabIndex        =   0
      Top             =   75
      Width           =   900
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "Mensaje"
      End
   End
End
Attribute VB_Name = "FrmRegion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private GRABAR As Integer
Private Criterio As String
Private CODIGO As Double, NOMBRE  As String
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
  GRABAR = 2
  Call MoverCursor
  DataGrid1.Enabled = False
  TxtCodigo.Locked = True
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  CmdEditar.Enabled = False
  TxtNombre.SetFocus

End Sub
Private Sub CmdEliminar_Click()


 If Rs2.State = adStateClosed Then Exit Sub
 If Rs2.RecordCount = 0 Then Exit Sub
  If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
     CODIGO = 0 & Rs2!CODIGO
     
     sSql = "SELECT Organizacion.idregion FROM Organizacion " & _
     "WHERE Organizacion.idregion = ?"
     RsC.Source = SQLParams(sSql, CODIGO)
     RsC.Open
     If RsC.RecordCount > 0 Then
        Resp = MsgBox("No se puede eliminar el registro porque esta asociado a otro registro", vbExclamation)
        RsC.Close: Exit Sub
     End If
     RsC.Close

  
     sSql = "DELETE FROM Region WHERE codigo = ?"
     Cmd.CommandText = SQLParams(sSql, CODIGO)
     Cmd.Execute
     
     Call Actualizar
     Call BotonesMantenimiento(True)
     Call BotonesGrabar(False)

     If Rs2.RecordCount <= 0 Then
        Call BotonesMantenimiento(False)
     End If
  End If
  
 
  
End Sub






Private Sub CmdGrabar_Click()
  If Trim(TxtNombre.Text) = "" Then
     MsgBox ("Por favor Ingrese Nombre de la Region")
     TxtNombre.SetFocus
     Exit Sub
  End If
  
  Call Variables
  If GRABAR = 1 Then
     sSql = "INSERT INTO Region (nombre) VALUES ('?')"
     Cmd.CommandText = SQLParams(sSql, NOMBRE)
     Cmd.Execute
    ElseIf GRABAR = 2 Then
     sSql = "UPDATE Region SET nombre = '?' WHERE codigo = ?"
     Cmd.CommandText = SQLParams(sSql, NOMBRE, CODIGO)
     Cmd.Execute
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
Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
   On Error Resume Next
  Select Case Index
    Case 0: If Rs2.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs2.MoveFirst
    Case 1:
        Rs2.Move -1
        If Rs2.BOF = True Then Rs2.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje
    Case 2:
        Rs2.Move 1
        If Rs2.EOF = True Then Rs2.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje
    Case 3:
        If Rs2.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs2.MoveLast
  End Select
 On Error GoTo 0
End Sub



Private Sub CmdRevertir_Click()
    GRABAR = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    Call PObj(Me, True, True)
    TxtNombre.SetFocus
    DataGrid1.Enabled = True
    If Rs2.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
End Sub
Private Sub CmdSalir_Click()
  Unload Me
End Sub

Private Sub CmdOrdenar_Click()
  FraBuscar.Visible = False
  FraBotones.Visible = False
  FraOrdenar.Visible = True
End Sub




Private Sub Form_Initialize()
  If TxtNombre.Visible = True Then TxtNombre.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
  GRABAR = 1
  Call PObj(Me, True, False)
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)

  Call Actualizar
  
  Me.Height = 5200
  Me.Width = 9800

End Sub
Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEditar.Enabled = Estado: CmdEliminar.Enabled = Estado
  CmdBuscar.Enabled = Estado: CmdOrdenar.Enabled = Estado

  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  
  If GRABAR = 2 Then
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
  sSql = "SELECT  codigo, ubi, nombre FROM  Region ? ORDER BY nombre"
  Rs2.Source = SQLParams(sSql, sCriterio)
  Rs2.Open
  Set DataGrid1.DataSource = Rs2
  Call sGrid
End Sub

Private Sub sGrid()
    Call PGrid(Me, -1, 2)
    Call PGrid(Me, 2, 3500, "Nombre")
End Sub

Private Sub Variables()
  CODIGO = Val(Trim(TxtCodigo.Text))
  NOMBRE = PCaracter(Trim(TxtNombre.Text))
End Sub

Private Sub MoverCursor()
  If Rs2.EOF = True Or Rs2.BOF = True Then Exit Sub
     TxtCodigo.Text = "" & Rs2(0)
     TxtNombre.Text = "" & Rs2!NOMBRE
End Sub
Private Sub PosicionarControles()

  DataGrid1.Move 100, 850, Me.Width - 300, Me.Height - 2350
  FraBotones.Move 100, DataGrid1.Top + DataGrid1.Height + 100, DataGrid1.Width
  FraOrdenar.Move FraBotones.Left, FraBotones.Top, DataGrid1.Width
  FraBuscar.Move FraBotones.Left, FraBotones.Top, DataGrid1.Width
  CmdSalir.Move FraBotones.Width - CmdSalir.Width - 50
      
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If GRABAR = 2 Then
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



Private Sub OptB_Click(Index As Integer)
  TxtBuscar.SetFocus
End Sub

Private Sub OptO_Click(Index As Integer)
  Campo = Switch(OptO(0).Value = True, Trim(Rs2(0).Name), OptO(1).Value = True, "NOMBRE")
   
  Rs2.Sort = Campo
  
  FraBotones.Visible = True
  FraOrdenar.Visible = False
  OptO(0).Value = False
  OptO(1).Value = False

End Sub


Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then
     If OptB(0).Value = True Then Criterio = " WHERE codigo = " & Val(Trim(TxtBuscar.Text))
     If OptB(1).Value = True Then Criterio = " WHERE nombre LIKE  '" & TxtBuscar.Text & "%' "
     
     Call Actualizar(Criterio)
     
     FraBuscar.Visible = False: FraBotones.Visible = True
     Call BotonesMantenimiento(True)
     If Rs2.RecordCount = 0 Then
        MnuMensaje.Caption = "No se encontraron coincidencias": PopupMenu Mensaje:
        Call BotonesMantenimiento(False)
        CmdBuscar.Enabled = True
     End If

     TxtBuscar.Text = ""
     If Err Then MnuMensaje.Caption = "Error al introducir datos": PopupMenu Mensaje:

    
  End If
End Sub
