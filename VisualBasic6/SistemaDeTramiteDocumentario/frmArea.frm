VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmArea 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Area"
   ClientHeight    =   6840
   ClientLeft      =   2685
   ClientTop       =   2160
   ClientWidth     =   10185
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6840
   ScaleWidth      =   10185
   Begin VB.TextBox txtSigla 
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
      Height          =   405
      Left            =   8775
      MaxLength       =   5
      TabIndex        =   13
      Tag             =   "Dato"
      Top             =   360
      Width           =   1305
   End
   Begin VB.TextBox txtNombre 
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
      Height          =   690
      Left            =   615
      MaxLength       =   150
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   12
      Tag             =   "Dato"
      Top             =   90
      Width           =   8100
   End
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1140
      Left            =   45
      TabIndex        =   4
      Top             =   5625
      Width           =   10035
      Begin VB.CommandButton CmdElimina 
         Appearance      =   0  'Flat
         Caption         =   "Eliminar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   2550
         Picture         =   "frmArea.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar"
         Top             =   60
         Width           =   800
      End
      Begin VB.CommandButton CmdSale 
         Appearance      =   0  'Flat
         Caption         =   "&Salir"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   9180
         Picture         =   "frmArea.frx":1CCA
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Salir"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdCancela 
         Appearance      =   0  'Flat
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   1740
         Picture         =   "frmArea.frx":3994
         Style           =   1  'Graphical
         TabIndex        =   8
         Tag             =   "Edita"
         ToolTipText     =   "Cancelar"
         Top             =   60
         Width           =   800
      End
      Begin VB.CommandButton CmdEdita 
         Appearance      =   0  'Flat
         Caption         =   "E&ditar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   900
         Picture         =   "frmArea.frx":565E
         Style           =   1  'Graphical
         TabIndex        =   7
         Tag             =   "Edita"
         ToolTipText     =   "Editar"
         Top             =   60
         Width           =   800
      End
      Begin VB.CommandButton CmdGraba 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   75
         Picture         =   "frmArea.frx":7328
         Style           =   1  'Graphical
         TabIndex        =   6
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton cmdBusca 
         Appearance      =   0  'Flat
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   3375
         Picture         =   "frmArea.frx":8FF2
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Buscar"
         Top             =   75
         Width           =   800
      End
      Begin MSComctlLib.Toolbar tbrCursor 
         Height          =   360
         Left            =   6060
         TabIndex        =   11
         Top             =   420
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   635
         ButtonWidth     =   609
         ButtonHeight    =   582
         Appearance      =   1
         Style           =   1
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   4
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "atras"
               Object.ToolTipText     =   "Ir al principio"
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "atrasuno"
               Object.ToolTipText     =   "Retroceder un registro"
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "adelanteuno"
               Object.ToolTipText     =   "Avanzar un registro"
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "adelante"
               Object.ToolTipText     =   "Al final"
            EndProperty
         EndProperty
         BorderStyle     =   1
      End
   End
   Begin VB.Frame fraBusca 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1140
      Left            =   75
      TabIndex        =   0
      Top             =   7680
      Width           =   10275
      Begin VB.TextBox txtBusca 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1575
         TabIndex        =   3
         Top             =   450
         Width           =   4365
      End
      Begin VB.OptionButton optBusca 
         BackColor       =   &H00000000&
         Caption         =   "Area"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   0
         Left            =   150
         TabIndex        =   2
         Top             =   450
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.CommandButton cmdAtras 
         Appearance      =   0  'Flat
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   9375
         Picture         =   "frmArea.frx":9EBC
         Style           =   1  'Graphical
         TabIndex        =   1
         Tag             =   "Edita"
         ToolTipText     =   "Cancelar"
         Top             =   75
         Width           =   800
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmArea.frx":BB86
      Height          =   4785
      Left            =   75
      TabIndex        =   14
      Top             =   810
      Width           =   10035
      _ExtentX        =   17701
      _ExtentY        =   8440
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   20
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
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Área"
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
      Left            =   60
      TabIndex        =   17
      Top             =   90
      Width           =   450
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Sigla"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8775
      TabIndex        =   16
      Top             =   90
      Width           =   480
   End
   Begin VB.Label lblCodigo 
      BackColor       =   &H00FFC0FF&
      Caption         =   "Label2"
      Height          =   240
      Left            =   60
      TabIndex        =   15
      Tag             =   "Dato"
      Top             =   390
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "frmArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private objFunciones As ClsFunciones
Private Rs As ADODB.Recordset
Private bytAccion As Byte, bolActualizo As Boolean

Private Sub tbrCursor_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "atras":
        On Error Resume Next
        If Rs.BOF = True Then mnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs.MoveFirst
        On Error GoTo 0
    Case "atrasuno":
        On Error Resume Next
        Rs.Move -1
        If Rs.BOF = True Then Rs.Move 1: mnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje
        On Error GoTo 0
    Case "adelante":
        On Error Resume Next
        If Rs.EOF = True Then mnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs.MoveLast
        On Error GoTo 0
    Case "adelanteuno":
        On Error Resume Next
        Rs.Move 1
        If Rs.EOF = True Then Rs.Move -1:  mnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje
        On Error GoTo 0
    End Select
End Sub

Private Sub Actualizar(Optional strCriterio As String = "")
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(objFunciones.Prm( _
    "Select Area.codigo, Area.nombre, Area.sigla From Area " & _
    "Where Area.codigo <> 0 ?", strCriterio & " Order By Area.nombre "))
    
    Set DataGrid1.DataSource = Rs
    
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Caption = "Área"
    DataGrid1.Columns(1).Width = 7700
    DataGrid1.Columns(2).Caption = "Sigla"
    DataGrid1.Columns(2).Width = 800
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)
    
    CmdEdita.Enabled = Estado: CmdElimina.Enabled = Estado
    tbrCursor.Enabled = Estado
    
End Sub

Private Sub cmdAtras_Click()
    fraBusca.Visible = False
End Sub

Private Sub cmdBusca_Click()
    fraBusca.Move FraBotones.Left, FraBotones.Top, FraBotones.Width, FraBotones.Height
    fraBusca.ZOrder
    fraBusca.Visible = True
    txtBusca.SetFocus
End Sub

Private Sub CmdEdita_Click()
    bytAccion = 2
    Call MoverCursor
    DataGrid1.Enabled = False
    Call BotonesMantenimiento(False)
    Call BotonesGrabar(True)
    CmdEdita.Enabled = False
    txtNombre.SetFocus
    
End Sub

Private Sub CmdElimina_Click()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
        
        'Pregunta al eliminar
        
        Dim Rc As ADODB.Recordset, objConexion As ClsConexion
        Set objConexion = New ClsConexion
        Set Rc = New ADODB.Recordset
        Set Rc = objConexion.Consulta( _
        objFunciones.Prm("Select idarea From Personal Where idarea = ?", 0 & Rs!Codigo))
        
        If Rc.RecordCount > 0 Then
            MsgBox ("No se puede eliminar el registro porque esta asociado a otro registro")
            Exit Sub
        End If
        
        objConexion.Actualizacion (objFunciones.Prm("Delete From Area Where codigo = ?", 0 & Rs!Codigo))
        
        Call Actualizar
        Call BotonesMantenimiento(True)
        Call BotonesGrabar(False)
        
        If Rs.RecordCount <= 0 Then
            Call BotonesMantenimiento(False)
        End If
        
        bolActualizo = True
        
        Set Rc = Nothing
        Set objConexion = Nothing
    End If
    
End Sub



Private Sub CmdGraba_Click()
    
    If Trim(txtNombre.Text) = "" Then
        MsgBox ("Por favor Ingrese Nombre")
        txtNombre.SetFocus
        Exit Sub
    End If
    If Trim(txtSigla.Text) = "" Then
        MsgBox ("Por favor Ingrese Sigla del Área")
        txtSigla.SetFocus
        Exit Sub
    End If
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    If bytAccion = 1 Then
        objConexion.Actualizacion ( _
        objFunciones.Prm("?Insert Into Area (nombre, sigla) Values ('?','?')", _
        UCase(Trim(txtNombre.Text)), UCase(Trim(txtSigla.Text))))
    ElseIf bytAccion = 2 Then
        objConexion.Actualizacion ( _
        objFunciones.Prm("Update Area Set nombre = '?', sigla = '?' Where codigo = ? ", _
        UCase(Trim(txtNombre.Text)), UCase(Trim(txtSigla.Text)), Val(lblCodigo.Caption)))
    End If
    
    Set objConexion = Nothing
    
    Call Actualizar
    
    DataGrid1.Enabled = True
    
    objFunciones.ActualizaObjeto Me, True, True
    txtNombre.SetFocus
    
    bytAccion = 1
    bolActualizo = True
    Call BotonesGrabar(False)
    Call BotonesMantenimiento(True)
    
    
    
End Sub

Private Sub CmdCancela_Click()
    bytAccion = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    objFunciones.ActualizaObjeto Me, True, True
    DataGrid1.Enabled = True
    If Rs.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
    txtNombre.SetFocus
    
End Sub
Private Sub CmdSale_Click()
    Unload Me
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    tbrCursor.ImageList = FrmDibujos.Image16
    tbrCursor.Buttons("adelante").Image = "adelante"
    tbrCursor.Buttons("adelanteuno").Image = "adelanteuno"
    tbrCursor.Buttons("atras").Image = "atras"
    tbrCursor.Buttons("atrasuno").Image = "atrasuno"
    
    
    Set objFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    Call Actualizar
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    
    objFunciones.ActualizaObjeto Me, True, True
    objFunciones.QuitarMenuFormulario (Me.hwnd)
    
    bytAccion = 1
    
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    CmdCancela.Enabled = Estado
End Sub
Private Sub MoverCursor()
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    lblCodigo.Caption = "" & Rs!Codigo
    txtSigla.Text = "" & Rs!Sigla
    txtNombre.Text = "" & Rs!Nombre
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    
    If UnloadMode = vbAppWindows Then '2 Fin de la sesión actual de Windows
    MsgBox ("Se esta cerrando la sesion actual de windows")
    'UnloadMode = vbFormMDIForm  '4 El formulario MDI secundario se está cerrando porque el formulario MDI también se está cerrando
ElseIf UnloadMode = vbFormCode Then  '1 Se invocó al método Unload desde el código
ElseIf UnloadMode = vbFormControlMenu Then '0 El usuario ha elegido el comando Cerrar del cuadro de menú Control de un formulario
MsgBox ("Se esta cerrando con el boton X de la barra de Titulo")
ElseIf UnloadMode = vbAppTaskManager Then '3 El Administrador de tareas de Windows está cerrando la aplicación
MsgBox ("Se esta cerrando por el administrador de Tareas")
End If
If bytAccion = 2 Then
    Dim Resp
    Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
    If Resp = vbYes Then
        If Len(Trim(lblCodigo.Caption)) > 0 Then CmdGraba_Click
    ElseIf Resp = vbCancel Then
        Cancel = True
        Exit Sub
    End If
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    Set objFunciones = Nothing
    Set Rs = Nothing
End Sub

Private Sub txtBusca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Dim strCriterio As String
        If Trim(txtBusca.Text) = "" Then Exit Sub
        
        If optBusca(0).Value = True Then strCriterio = " And Area.nombre Like '%" & Trim(txtBusca.Text) & "%'"
        
        Actualizar strCriterio
        
        BotonesMantenimiento True
        
        If Rs.RecordCount = 0 Then
            mnuMensaje.Caption = "No se encontraron coincidencias"
            PopupMenu Mensaje, , Me.Width, 0
            BotonesMantenimiento False
        End If
        txtBusca.Text = ""
        
        fraBusca.Visible = False
    End If
End Sub







