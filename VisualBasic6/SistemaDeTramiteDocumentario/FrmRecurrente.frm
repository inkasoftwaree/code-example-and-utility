VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmRecurrente 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Recurrente"
   ClientHeight    =   5610
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10785
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRecurrente.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   10785
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSeleccionar 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   500
      Left            =   10125
      Picture         =   "FrmRecurrente.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   34
      ToolTipText     =   "Seleccionar Recurrente"
      Top             =   150
      Width           =   500
   End
   Begin VB.CommandButton CmdCargo 
      BackColor       =   &H00000000&
      Height          =   330
      Left            =   75
      MaskColor       =   &H00000000&
      Picture         =   "FrmRecurrente.frx":1994
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2400
      Width           =   90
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
      Height          =   330
      Left            =   6300
      TabIndex        =   33
      Top             =   300
      Width           =   3765
   End
   Begin VB.OptionButton OptB 
      BackColor       =   &H00000000&
      Caption         =   "No&mbre"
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
      Height          =   255
      Index           =   1
      Left            =   4875
      TabIndex        =   32
      Top             =   375
      Width           =   1275
   End
   Begin VB.OptionButton OptB 
      BackColor       =   &H00000000&
      Caption         =   "Rec&urrente"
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
      Height          =   255
      Index           =   0
      Left            =   4875
      TabIndex        =   31
      Top             =   150
      Value           =   -1  'True
      Width           =   1425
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
      Left            =   1725
      Picture         =   "FrmRecurrente.frx":1ADE
      Style           =   1  'Graphical
      TabIndex        =   30
      TabStop         =   0   'False
      ToolTipText     =   "Primer Registros"
      Top             =   3675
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
      Left            =   2250
      Picture         =   "FrmRecurrente.frx":222F
      Style           =   1  'Graphical
      TabIndex        =   29
      TabStop         =   0   'False
      ToolTipText     =   "Anterior Registros"
      Top             =   3675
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
      Left            =   2775
      Picture         =   "FrmRecurrente.frx":29A7
      Style           =   1  'Graphical
      TabIndex        =   28
      TabStop         =   0   'False
      ToolTipText     =   "Siguiente Registro"
      Top             =   3675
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
      Left            =   3300
      Picture         =   "FrmRecurrente.frx":3117
      Style           =   1  'Graphical
      TabIndex        =   27
      TabStop         =   0   'False
      ToolTipText     =   "Ultimo Registro Registro"
      Top             =   3675
      Width           =   450
   End
   Begin VB.TextBox TxtLE 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   75
      MaxLength       =   8
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   375
      Width           =   1155
   End
   Begin VB.TextBox TxtRecurrente 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   75
      MaxLength       =   100
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   1050
      Width           =   3700
   End
   Begin VB.Frame FraOrdenar 
      BackColor       =   &H00000000&
      Height          =   950
      Left            =   75
      TabIndex        =   19
      Top             =   5700
      Visible         =   0   'False
      Width           =   3225
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "C&odigo"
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
         Height          =   270
         Index           =   0
         Left            =   75
         TabIndex        =   22
         Top             =   75
         Width           =   1185
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Recurrente"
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
         Height          =   255
         Index           =   1
         Left            =   75
         TabIndex        =   21
         Top             =   300
         Width           =   1560
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Nombre"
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
         Height          =   255
         Index           =   2
         Left            =   75
         TabIndex        =   20
         Top             =   525
         Width           =   1185
      End
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   2700
      TabIndex        =   18
      Tag             =   "Dato"
      Top             =   2775
      Width           =   780
   End
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      Height          =   930
      Left            =   75
      TabIndex        =   12
      Top             =   4575
      Width           =   3255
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
         Left            =   2700
         Picture         =   "FrmRecurrente.frx":3861
         Style           =   1  'Graphical
         TabIndex        =   35
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   500
      End
      Begin VB.CommandButton CmdOrdenar 
         Appearance      =   0  'Flat
         Caption         =   "&Orde"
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
         Left            =   1650
         Picture         =   "FrmRecurrente.frx":412B
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Buscar Registro"
         Top             =   75
         Width           =   500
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
         Picture         =   "FrmRecurrente.frx":538D
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Grabar Orden de Pedido"
         Top             =   75
         Width           =   500
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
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
         Left            =   1125
         Picture         =   "FrmRecurrente.frx":65EF
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Revertir Operacion"
         Top             =   75
         Width           =   500
      End
      Begin VB.CommandButton CmdEditar 
         Appearance      =   0  'Flat
         Caption         =   "&Edita"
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
         Left            =   600
         Picture         =   "FrmRecurrente.frx":7851
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Editar Registro"
         Top             =   75
         Width           =   500
      End
      Begin VB.CommandButton CmdEliminar 
         Appearance      =   0  'Flat
         Caption         =   "&Delet"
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
         Left            =   2175
         Picture         =   "FrmRecurrente.frx":811B
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar Registro"
         Top             =   75
         Width           =   500
      End
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   1350
      MaxLength       =   100
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   375
      Width           =   3330
   End
   Begin VB.TextBox TxtTelefono 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   1275
      MaxLength       =   12
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   1725
      Width           =   1980
   End
   Begin VB.TextBox TxtDireccion 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      MaxLength       =   10
      TabIndex        =   11
      Tag             =   "Dato"
      Top             =   3150
      Width           =   3700
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmRecurrente.frx":937D
      Height          =   4710
      Left            =   4575
      TabIndex        =   23
      Top             =   750
      Width           =   5835
      _ExtentX        =   10292
      _ExtentY        =   8308
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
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
         MarqueeStyle    =   1
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00FFFFFF&
      Height          =   615
      Left            =   4800
      Top             =   75
      Width           =   5865
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&LE/DNI"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   4
      Tag             =   "No"
      Top             =   75
      Width           =   660
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente (Cargo y/o Institución)"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   0
      Tag             =   "No"
      Top             =   750
      Width           =   3435
   End
   Begin VB.Label LblClase 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ca&rgo"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   8
      Tag             =   "No"
      Top             =   2100
      Width           =   570
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ID"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   2325
      TabIndex        =   26
      Top             =   2850
      Width           =   240
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente (&Nombre)"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1350
      TabIndex        =   2
      Tag             =   "No"
      Top             =   75
      Width           =   2070
   End
   Begin VB.Label LblIDCargo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDCargo"
      Height          =   240
      Left            =   1725
      TabIndex        =   25
      Tag             =   "Dato"
      Top             =   2070
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Telefono"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1275
      TabIndex        =   6
      Tag             =   "No"
      Top             =   1425
      Width           =   855
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Direcccio&n"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   10
      Tag             =   "No"
      Top             =   2850
      Width           =   1020
   End
   Begin VB.Image ImgDatos 
      Height          =   825
      Left            =   75
      Picture         =   "FrmRecurrente.frx":9392
      Top             =   3600
      Width           =   825
   End
   Begin VB.Label LblCargo 
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   150
      TabIndex        =   24
      Tag             =   "Dato"
      Top             =   2400
      Width           =   3610
   End
   Begin VB.Image CmdTipoCargo 
      Height          =   240
      Left            =   750
      Picture         =   "FrmRecurrente.frx":B9AC
      ToolTipText     =   "Nuevo cargo"
      Top             =   2100
      Width           =   240
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMEnsaje"
      End
   End
End
Attribute VB_Name = "FrmRecurrente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGO As Integer, RECURRENTE As String, NOMBRE As String
Private LE As String, IDCARGO As Integer, TELEFONO As String, DIRECCION As String
Private CRITERIOBUSCAR As String



Private Sub Actualizar(Optional sCriterio As String = "")
  If Rs2.State = adStateOpen Then Rs2.Close
  sSql = "SELECT Recurrente.codigo AS codigo, " & _
  "Recurrente.recurrente AS Recurrente, Recurrente.nombre AS Nombre, " & _
  "TipoCargo.nombre AS cargo,  " & _
  "Recurrente.le AS le, Recurrente.idcargo AS idcargo, Recurrente.le AS le, " & _
  "Recurrente.telefono AS telefono, Recurrente.direccion AS direccion " & _
  "FROM Recurrente LEFT JOIN TipoCargo ON Recurrente.idcargo = TipoCargo.Codigo " & _
  "WHERE Recurrente.codigo <> 0 ? "
 
  Rs2.Source = SQLParams(sSql, sCriterio)
  Rs2.Open
  Set DataGrid1.DataSource = Rs2
  Call sGrid
  
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEditar.Enabled = Estado: CmdEliminar.Enabled = Estado
  'CmdBuscar.Enabled = Estado: CmdOrdenar.Enabled = Estado

  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  
 ' If Grabar = 2 Then
   '  CmdBuscar.Enabled = False
  ' Else
  '   CmdBuscar.Enabled = True
  'End If
  
End Sub



Private Sub CmdCargo_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Cargo"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDCargo.Caption = TConsulta.ID
     LblCargo.Caption = TConsulta.NOMBRE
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



Private Sub CmdOrdenar_Click()
  FraBotones.Visible = False
  FraOrdenar.Visible = True
End Sub




Private Sub CmdEditar_Click()
  GRABAR = 2
  Call MoverCursor
  DataGrid1.Enabled = False
  TxtCodigo.Locked = True
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  CmdEditar.Enabled = False

End Sub

Private Sub CmdEliminar_Click()

 If Rs2.State = adStateClosed Then Exit Sub
 If Rs2.RecordCount = 0 Then Exit Sub
  If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
     CODIGO = 0 & Rs2!CODIGO
     
     'Pregunta al eliminar
     sSql = "SELECT Documento.idrecurrente FROM Documento WHERE Documento.idrecurrente = '?' "
     RsC.Source = SQLParams(sSql, CODIGO)
     RsC.Open
     If RsC.RecordCount > 0 Then
        Resp = MsgBox("No se puede eliminar el Recurrente porque esta enlazado a documentos", vbExclamation)
        RsC.Close: Exit Sub
     End If
     RsC.Close
       
     sSql = "DELETE FROM Recurrente WHERE CODIGO = ?"
     Cmd.CommandText = SQLParams(sSql, CODIGO)
     Cmd.Execute

     
     Call Actualizar
     Call BotonesMantenimiento(True)
     Call BotonesGrabar(False)
     Call PObj(Me, Blanquea)

     If Rs2.RecordCount <= 0 Then
        Call BotonesMantenimiento(False)
     End If
  End If
  
End Sub

Private Sub CmdGrabar_Click()

  If Trim(TxtNombre.Text) = "" And Trim(TxtRecurrente.Text) = "" Then
     MsgBox ("Por favor Ingrese la Institucion o nombre de la persona Representante")
     TxtRecurrente.SetFocus
     Exit Sub
  End If
  
  Call Variables

  
  If GRABAR = 1 Then
     sSql = "INSERT INTO Recurrente (recurrente, nombre, le, idcargo, telefono, " & _
     "direccion) VALUES ('?','?','?','?','?','?')"
     Cmd.CommandText = SQLParams(sSql, RECURRENTE, NOMBRE, LE, IDCARGO, TELEFONO, DIRECCION)
     Cmd.Execute
     
     If RsC.State = adStateOpen Then RsC.Close
     sSql = "SELECT SCOPE_IDENTITY() AS CODIGO"
     RsC.Source = sSql
     RsC.Open
     If RsC.RecordCount <> 0 Then
        CODIGO = 0 & RsC!CODIGO
     End If
     RsC.Close
     
    
    ElseIf GRABAR = 2 Then
     sSql = "UPDATE Recurrente SET recurrente = '?', nombre = '?', le = '?', idcargo = '?', " & _
     "telefono = '?', direccion = '?' WHERE codigo = ? "
     Cmd.CommandText = SQLParams(sSql, RECURRENTE, NOMBRE, LE, IDCARGO, TELEFONO, DIRECCION, CODIGO)
     Cmd.Execute
     
     CODIGO = Val(Trim(TxtCodigo.Text))
     
  End If
  
  Call Actualizar

  DataGrid1.Enabled = True
 
  Call PObj(Me, Blanquea)

 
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
    Call PObj(Me, Blanquea)
    DataGrid1.Enabled = True
    If Rs2.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If


End Sub
Private Sub CmdSalir_Click()
    Unload Me
End Sub
Private Sub PosicionarControles()
  DataGrid1.Height = (Me.Height - DataGrid1.Top) - 500
 ' FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 100, DataGrid1.Width
  FraOrdenar.Move FraBotones.Left, FraBotones.Top
End Sub
Private Sub sGrid()



 Call PGrid(Me, -1, 8)
 Call PGrid(Me, 1, 2900, "Recurrente (Inst.)")
 Call PGrid(Me, 2, 2500, "Nombre (Representante)")
End Sub










Private Sub CmdSeleccionar_Click()
If Rs2.State = adStateClosed Then Exit Sub
 If Rs2.RecordCount = 0 Then Exit Sub
 TConsulta.Pin = True
 TConsulta.ID = 0 & Rs2!CODIGO
 TConsulta.NOMBRE = "" & Rs2!RECURRENTE & " - " & Rs2!NOMBRE
 Unload Me
End Sub

Private Sub CmdTipoCargo_Click()
   TConsulta.NOMBRE = "Cargo"
   FrmClase.Show vbModal
End Sub



Private Sub Form_Activate()
  If TConsulta.NOMBRE = "Documento" Then
     CmdSeleccionar.Enabled = True
     Me.WindowState = 2
     If TxtBuscar.Visible = True Then TxtBuscar.SetFocus
  End If
End Sub

Private Sub Form_Initialize()
  DataGrid1.Splits(0).Size = 650
  DataGrid1.Splits(0).AllowSizing = False
  DataGrid1.Splits(0).SizeMode = dbgExact
    If TxtNombre.Visible = True Then TxtNombre.SetFocus
    

    
End Sub




Private Sub Form_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
  GRABAR = 1
  FrmPrincipal.Cajacomun.Filter = "*.bmp; *.gif; *.jpg|*.bmp; *.gif; *.jpg" 'Commondialog"
  
  Call PObj(Me, Ambos, True)
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)
  
  Call Actualizar
  Call BasInicio.PConectaPadron(True)
  


End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub
Private Sub MoverCursor()

  If Rs2.State = adStateClosed Then Exit Sub
  If Rs2.EOF = True Or Rs2.BOF = True Then Exit Sub
  
  TxtCodigo.Text = "" & Rs2!CODIGO
  TxtRecurrente.Text = "" & Rs2!RECURRENTE
  TxtNombre.Text = "" & Rs2!NOMBRE
  TxtLE.Text = "" & Rs2!LE
  LblIDCargo.Caption = "" & Rs2!IDCARGO
  LblCargo.Caption = "" & Rs2!CARGO
  
  

  TxtTelefono.Text = "" & Rs2!TELEFONO
  TxtDireccion.Text = "" & Rs2!DIRECCION

End Sub

Private Sub Variables()

  CODIGO = Val(Trim(TxtCodigo.Text))
  RECURRENTE = UCase(Trim(TxtRecurrente.Text))
  
  NOMBRE = UCase(PCaracter(Trim(TxtNombre.Text)))
  LE = Trim(TxtLE.Text)
  IDCARGO = Val(Trim(LblIDCargo.Caption))
  TELEFONO = Trim(TxtTelefono.Text)
  DIRECCION = UCase(Trim(TxtDireccion.Text))
    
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









Private Sub ImgDatos_Click()
  If Cn2.State = adStateClosed Then Exit Sub
     If Len(Trim(TxtLE.Text)) < 8 Then
        MsgBox ("Ingrese Correctamente el LE/DNI")
        Exit Sub
     End If
     
     Call BasInicio.PBuscaPadron(" AND numdle = '" & Trim(TxtLE.Text) & "' ")
     If RsPadron.RecordCount <> 0 Then
     sSql = "SELECT nombre AS Nombre, apepat AS paterno, apemat AS materno, " & _
        "numdle AS le,  CASE WHEN codsex = '1' THEN 'Masculino' ELSE 'Femenino' END AS sexo, " & _
        "Ubigeo.nomdpt AS departamento, Ubigeo.nompro AS provincia, Ubigeo.nomdis AS disrito, " & _
        "CONVERT ( datetime , fecnac,103) AS nacimiento "
         Dim Msg As String
         Msg = "Nombre                     : " & RsPadron!NOMBRE & Chr(13)
         Msg = Msg & "Apellido Paterno      : " & RsPadron!paterno & Chr(13)
         Msg = Msg & "Apellido Materno     : " & RsPadron!materno & Chr(13)
         Msg = Msg & "Sexo                         : " & RsPadron!SEXO & Chr(13)
         Msg = Msg & "<Lugar de Incripcion>     " & Chr(13)
         Msg = Msg & "Departamento           : " & RsPadron!departamento & Chr(13)
         Msg = Msg & "Provincia                  : " & RsPadron!provincia & Chr(13)
         Msg = Msg & "Distrito                     : " & RsPadron!distrito & Chr(13)
         Msg = Msg & "Fecha de Nacimiento : " & RsPadron!nacimiento & Chr(13)
           
         MsgBox (Msg)
      Else
        
        MsgBox ("Persona no Encontrada")
     End If
End Sub





Private Sub LblCargo_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdCargo_Click
     ElseIf Button = 2 Then
       LblIDCargo.Caption = 0
       LblCargo.Caption = ""
    End If
End Sub



Private Sub OptB_Click(Index As Integer)
    TxtBuscar.SetFocus
End Sub

Private Sub OptO_Click(Index As Integer)
  If OptO(0).Value = True Then Campo = "codigo"
  If OptO(1).Value = True Then Campo = "recurrente"
  If OptO(2).Value = True Then Campo = "nombre"
  Rs2.Sort = Campo
  FraBotones.Visible = True
  FraOrdenar.Visible = False
  For I = 0 To OptO.Count - 1
      OptO(I).Value = False
  Next I
End Sub

Private Sub TxtBuscar_Change()

  If OptB(0).Value = True Then
     Criterio = " AND Recurrente.recurrente LIKE '%" & Trim(TxtBuscar.Text) & "%' "
    ElseIf OptB(1).Value = True Then
     Criterio = " AND Recurrente.nombre LIKE '%" & Trim(TxtBuscar.Text) & "%' "
  End If
  Call Actualizar(Criterio)
  
End Sub

Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = 13 Then
      If CmdSeleccionar.Enabled = True Then
         CmdSeleccionar_Click
      End If
   End If
End Sub

Private Sub TxtLE_KeyDown(KeyCode As Integer, Shift As Integer)
 If GRABAR = 0 Then Exit Sub
  
  If KeyCode = 13 Then
     If Len(Trim(TxtLE.Text)) < 8 Then
        MsgBox ("Ingrese Correctamente el LE/DNI")
        Exit Sub
     End If
     
     Call BasInicio.PBuscaPadron(" AND numdle = '" & Trim(TxtLE.Text) & "' ")
     If RsPadron.RecordCount <> 0 Then
     sSql = "SELECT nombre AS Nombre, apepat AS paterno, apemat AS materno, " & _
     "numdle AS le,  CASE WHEN codsex = '1' THEN 'Masculino' ELSE 'Femenino' END AS sexo, " & _
     "Ubigeo.nomdpt AS departamento, Ubigeo.nompro AS provincia, Ubigeo.nomdis AS disrito, " & _
     "CONVERT ( datetime , fecnac,103) AS nacimiento "
      
      TxtNombre.Text = "" & RsPadron!NOMBRE & ", " & RsPadron!paterno & " " & RsPadron!materno
        
      Else
      
     MnuMensaje.Caption = "Persona no encontrada en el Padron": PopupMenu Mensaje, , Me.Width, 0
      
     End If
  End If
End Sub


