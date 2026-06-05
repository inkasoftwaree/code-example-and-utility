VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmDocumento 
   BackColor       =   &H80000004&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Documento"
   ClientHeight    =   3420
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   7815
   Icon            =   "FrmDocumento.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3420
   ScaleWidth      =   7815
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtRuta 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   855
      Left            =   90
      Locked          =   -1  'True
      MaxLength       =   200
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   18
      Tag             =   "Dato"
      Top             =   780
      Width           =   3540
   End
   Begin VB.OptionButton OptDefecto 
      BackColor       =   &H80000004&
      Caption         =   "Defecto"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   1
      Left            =   90
      TabIndex        =   17
      Top             =   2040
      Width           =   1005
   End
   Begin VB.OptionButton OptDefecto 
      BackColor       =   &H80000004&
      Caption         =   "Normal"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   0
      Left            =   90
      TabIndex        =   16
      Top             =   1770
      Value           =   -1  'True
      Width           =   1005
   End
   Begin VB.CommandButton CmdAbrir 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   630
      Picture         =   "FrmDocumento.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   15
      Tag             =   "Dato"
      ToolTipText     =   "Abrir archivo para la foto"
      Top             =   420
      Width           =   330
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   2520
      TabIndex        =   11
      Tag             =   "Dato"
      Top             =   1860
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   900
      MaxLength       =   50
      TabIndex        =   10
      Tag             =   "Dato"
      Top             =   60
      Width           =   2730
   End
   Begin VB.Frame FraBotones 
      BackColor       =   &H80000004&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   90
      TabIndex        =   0
      Top             =   2400
      Width           =   7635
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
         Left            =   1410
         Picture         =   "FrmDocumento.frx":1054
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Revertir Operacion"
         Top             =   135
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
         Left            =   2115
         Picture         =   "FrmDocumento.frx":22B6
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar Registro"
         Top             =   135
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
         Left            =   2820
         Picture         =   "FrmDocumento.frx":3518
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Salir del Formulario"
         Top             =   135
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
         Picture         =   "FrmDocumento.frx":41E2
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Grabar"
         Top             =   135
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
         Left            =   735
         Picture         =   "FrmDocumento.frx":47A4
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Editar Cabecera del Expediente"
         Top             =   135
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
         Left            =   3525
         Picture         =   "FrmDocumento.frx":506E
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         ToolTipText     =   "Primer Registros"
         Top             =   270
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
         Left            =   4050
         Picture         =   "FrmDocumento.frx":57BF
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Anterior Registros"
         Top             =   270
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
         Left            =   4575
         Picture         =   "FrmDocumento.frx":5F37
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Siguiente Registro"
         Top             =   270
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
         Left            =   5100
         Picture         =   "FrmDocumento.frx":66A7
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Ultimo Registro Registro"
         Top             =   270
         Width           =   450
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmDocumento.frx":6DF1
      Height          =   2295
      Left            =   3690
      TabIndex        =   12
      Top             =   60
      Width           =   4020
      _ExtentX        =   7091
      _ExtentY        =   4048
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
      Caption         =   "&Ruta"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   90
      TabIndex        =   14
      Top             =   510
      Width           =   585
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   75
      TabIndex        =   13
      Top             =   150
      Width           =   885
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "Mensaje"
      End
   End
End
Attribute VB_Name = "FrmDocumento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private GRABAR As Integer
Private CODIGO As Integer, NOMBRE As String, Ruta As String, IDUSUARIO As Integer
Private DEFECTO As String * 1, CRITERIOBUSCAR As String

Private Sub Actualizar(Optional sCriterio As String = "")
  
  If Rs2.State = adStateOpen Then Rs2.Close
  sSql = "SELECT codigo, nombre, ruta, defecto FROM Documento WHERE idpersonal = " & Glo.IDUSARIO & " ? ORDER BY nombre"
 
  Rs2.Source = SQLParams(sSql, sCriterio)
  Rs2.Open
  Set DataGrid1.DataSource = Rs2
  DataGrid1.Columns(0).Width = 0
  DataGrid1.Columns(1).Caption = "Nombre"
  DataGrid1.Columns(2).Width = 0
  DataGrid1.Columns(3).Width = 0
  
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEdita.Enabled = Estado: CmdEliminar.Enabled = Estado


  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  

End Sub

Private Sub CmdAbrir_Click()
  FrmPrincipal.CajaComun.ShowOpen
  TxtRuta.Text = " " & FrmPrincipal.CajaComun.FileName
End Sub

Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  On Error Resume Next
     Select Case Index
            Case 0: If Rs2.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs2.MoveFirst
            Case 1: Rs2.Move -1
                    If Rs2.BOF = True Then Rs2.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje
            Case 2: Rs2.Move 1
                    If Rs2.EOF = True Then Rs2.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje
            Case 3: If Rs2.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs2.MoveLast
     End Select
  On Error GoTo 0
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
     CODIGO = 0 & Rs2!CODIGO
     

  
     sSql = "DELETE FROM Documento WHERE codigo = ?"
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

Private Sub CmdGraba_Click()
  If Trim(TxtNombre.Text) = "" Then
     MsgBox ("Por favor Ingrese Nombre")
     TxtNombre.SetFocus
     Exit Sub
  End If
  
  Call Variables
  
  If GRABAR = 1 Then
     PSqlAccion Insertar_o_Actualizar, SQLParams("INSERT INTO Documento (codigo, " & _
     "nombre, ruta, idpersonal,defecto) VALUES (S_DOCUMENTO.NEXTVAL,'?','?','?','?')", _
     NOMBRE, Ruta, Glo.IDUSARIO, DEFECTO)
    ElseIf GRABAR = 2 Then
     PSqlAccion Insertar_o_Actualizar, SQLParams("UPDATE Documento SET nombre = '?', ruta = '?', " & _
     "defecto = '?' WHERE codigo = ?", NOMBRE, Ruta, DEFECTO, CODIGO)
     CODIGO = Val(Trim(TxtCodigo.Text))
  End If
  Call Actualizar
  
   
  DataGrid1.Enabled = True
 
  Call PObj(Me, True, True)

 
  TxtCodigo.Locked = True
  TxtNombre.SetFocus
 
  GRABAR = 1
  OptDefecto(0).Value = True
  
  
  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)
  
  Call PDefecto

 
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
    OptDefecto(0).Value = True
    TxtNombre.SetFocus

End Sub
Private Sub CmdSalir_Click()
    Unload Me
    Set FrmDocumento = Nothing
    Call PCerrar
End Sub
Private Sub PosicionarControles()
  'DataGrid1.Height = Me.Height - 600
  'FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 100

 

      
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
  FrmPrincipal.CajaComun.Filter = "*.Doc|*.Doc" 'Commondialog"
  
  
  Call Actualizar
  
  RemoveMenu GetSystemMenu(Me.hWnd, 0), 6, MF_BYPOSITION
  
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub
Private Sub MoverCursor()

  If Rs2.State = adStateClosed Then Exit Sub
  If Rs2.EOF = True Or Rs2.BOF = True Then Exit Sub
  
  TxtCodigo.Text = "" & Rs2!CODIGO
  
  TxtNombre.Text = "" & Rs2!NOMBRE
  
  TxtRuta.Text = " " & Rs2!Ruta
  
  If Rs2!DEFECTO = 1 Then
     OptDefecto(1).Value = True
    Else
     OptDefecto(0).Value = True
  End If
End Sub

Private Sub Variables()
  CODIGO = Val(Trim(TxtCodigo.Text))
  NOMBRE = UCase(Trim(TxtNombre.Text))
  Ruta = UCase(Trim(TxtRuta.Text))
  
  If OptDefecto(0).Value = True Then
     DEFECTO = "0"
    ElseIf OptDefecto(1).Value = True Then
     PSqlAccion Insertar_o_Actualizar, SQLParams("UPDATE Documento SET defecto = '0' WHERE idpersonal = '?'", Glo.IDUSARIO)
     DEFECTO = "1"
     Glo.Ruta = Ruta
     Glo.DOCUMENTO = NOMBRE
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
  Call PDefecto

End Sub

Private Sub Form_Resize()
  Call PosicionarControles
End Sub









