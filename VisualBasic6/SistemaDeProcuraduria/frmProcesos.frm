VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmProceso 
   BackColor       =   &H80000004&
   Caption         =   "Proceso"
   ClientHeight    =   7560
   ClientLeft      =   3195
   ClientTop       =   2175
   ClientWidth     =   9480
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmProcesos.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7560
   ScaleWidth      =   9480
   Begin SIPROCURA.cCbo cbo 
      Height          =   375
      Left            =   90
      TabIndex        =   17
      Top             =   405
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   661
      BackColor       =   16777215
      ForeColor       =   0
      BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Frame fraBusca 
      BackColor       =   &H80000004&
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
      TabIndex        =   9
      Top             =   7575
      Width           =   9300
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
         Left            =   8400
         Picture         =   "frmProcesos.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   12
         Tag             =   "Edita"
         ToolTipText     =   "Cancelar"
         Top             =   75
         Width           =   800
      End
      Begin VB.OptionButton optBusca 
         BackColor       =   &H80000004&
         Caption         =   "SubTipo Soporte"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   0
         Left            =   150
         TabIndex        =   11
         Top             =   450
         Value           =   -1  'True
         Width           =   1965
      End
      Begin VB.TextBox txtBusca 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2475
         TabIndex        =   10
         Top             =   450
         Width           =   4365
      End
   End
   Begin VB.Frame FraBotones 
      BackColor       =   &H80000004&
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
      TabIndex        =   1
      Top             =   6390
      Width           =   9300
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
         Picture         =   "frmProcesos.frx":2594
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Buscar"
         Top             =   75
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
         Picture         =   "frmProcesos.frx":345E
         Style           =   1  'Graphical
         TabIndex        =   6
         Tag             =   "actualiza"
         ToolTipText     =   "Grabar"
         Top             =   75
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
         Picture         =   "frmProcesos.frx":5128
         Style           =   1  'Graphical
         TabIndex        =   5
         Tag             =   "actualiza"
         ToolTipText     =   "Editar"
         Top             =   60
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
         Left            =   1755
         Picture         =   "frmProcesos.frx":6DF2
         Style           =   1  'Graphical
         TabIndex        =   4
         Tag             =   "actualiza"
         ToolTipText     =   "Cancelar"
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
         Left            =   8400
         Picture         =   "frmProcesos.frx":8ABC
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Salir"
         Top             =   75
         Width           =   800
      End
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
         Picture         =   "frmProcesos.frx":A786
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Tag             =   "actualiza"
         ToolTipText     =   "Eliminar"
         Top             =   60
         Width           =   800
      End
      Begin MSComctlLib.Toolbar tbrCursor 
         Height          =   360
         Left            =   5445
         TabIndex        =   8
         Top             =   405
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
   Begin VB.TextBox txtNombre 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   690
      Left            =   4200
      MaxLength       =   80
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Tag             =   "Dato"
      Top             =   75
      Width           =   5145
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmProcesos.frx":C450
      Height          =   5520
      Left            =   75
      TabIndex        =   13
      Top             =   825
      Width           =   9285
      _ExtentX        =   16378
      _ExtentY        =   9737
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   40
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
   Begin VB.Label lblCodigo 
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   240
      Left            =   1275
      TabIndex        =   16
      Tag             =   "Dato"
      Top             =   75
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&SubTipo Soporte"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   2460
      TabIndex        =   15
      Top             =   75
      Width           =   1725
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Soporte"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   75
      TabIndex        =   14
      Top             =   75
      Width           =   1005
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu mnuMensaje 
         Caption         =   "mnuMensaje"
      End
   End
End
Attribute VB_Name = "frmProceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ObjFunciones As ClsFunciones
Private Rs As ADODB.Recordset
Private bytAccion As Byte, intNombreTabla As Integer, bolActualizo As Boolean
Private intCodigo As Integer, intNombre As String

Private Sub tbrCursor_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "atras":
        On Error Resume Next
        If Rs.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs.MoveFirst
        On Error GoTo 0
    Case "atrasuno":
        On Error Resume Next
        Rs.Move -1
        If Rs.BOF = True Then Rs.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje
        On Error GoTo 0
    Case "adelante":
        On Error Resume Next
        If Rs.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs.MoveLast
        On Error GoTo 0
    Case "adelanteuno":
        On Error Resume Next
        Rs.Move 1
        If Rs.EOF = True Then Rs.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje
        On Error GoTo 0
    End Select
End Sub

Private Sub Actualizar(Optional strCriterio As String = "")
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(ObjFunciones.Prm( _
    "SELECT Proceso.codigo AS codigo, Naturaleza.nombre AS naturaleza, " & _
    "Proceso.nombre AS proceso, Proceso.idnaturaleza AS idnaturaleza " & _
    "From Proceso " & _
    "Left Join Naturaleza ON Proceso.idnaturaleza = Naturaleza.codigo " & _
    "Where Proceso.codigo <> 0 ? ORDER BY Naturaleza.nombre, Proceso.nombre", strCriterio))
    
    Set DataGrid1.DataSource = Rs
    
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(2).Caption = "Naturaleza"
    DataGrid1.Columns(2).Width = 3000
    DataGrid1.Columns(3).Caption = "Proceso"
    DataGrid1.Columns(3).Width = 4000
    DataGrid1.Columns(4).Width = 0
        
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
        ObjFunciones.Prm("SELECT idproceso FROM Expediente WHERE idproceso = '?'", 0 & Rs!Codigo))
        
        If Rc.RecordCount > 0 Then
            MsgBox ("No se puede eliminar el registro porque esta asociado a otro registro")
            Exit Sub
        End If
        
        objConexion.Actualizacion (ObjFunciones.Prm("DELETE FROM Proceso WHERE codigo = ?", 0 & Rs!Codigo))
        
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
    If cbo.Codigo = 0 Then
        MsgBox ("Por favor Empresa a que pertenece el Área")
        Exit Sub
    End If
    
    If Trim(txtNombre.Text) = "" Then
        MsgBox ("Por favor Ingrese Nombre")
        txtNombre.SetFocus
        Exit Sub
    End If
    
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    If bytAccion = 1 Then
        
        objConexion.Actualizacion ( _
        ObjFunciones.Prm("?Insert Into Proceso (codigo, idnaturaleza, nombre) Values (S_PROCESO.NEXTVAL,?, '?')", _
        Val(cbo.Codigo), UCase(Trim(txtNombre.Text))))
        
    ElseIf bytAccion = 2 Then
        
        objConexion.Actualizacion ( _
        ObjFunciones.Prm("Update Proceso Set idnaturaleza= ?, nombre = '?' Where codigo = ? ", _
        Val(cbo.Codigo), UCase(Trim(txtNombre.Text)), Val(lblCodigo.Caption)))
    End If
    
    Set objConexion = Nothing
    
    Call Actualizar
    
    DataGrid1.Enabled = True
    
    ObjFunciones.ActualizaObjeto Me, True, True
    cbo.Codigo = 0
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
    ObjFunciones.ActualizaObjeto Me, True, True
    cbo.Codigo = 0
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
    cbo.EjecutaConsulta (comboProceso)
    cbo.Ancho 300
    
    tbrCursor.ImageList = FrmDibujos.Image16
    tbrCursor.Buttons("adelante").Image = "adelante"
    tbrCursor.Buttons("adelanteuno").Image = "adelanteuno"
    tbrCursor.Buttons("atras").Image = "atras"
    tbrCursor.Buttons("atrasuno").Image = "atrasuno"
    
    
    Set ObjFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    Call Actualizar
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    
    ObjFunciones.ActualizaObjeto Me, True, True
    ObjFunciones.QuitarMenuFormulario (Me.hwnd)
    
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
    cbo.Codigo = 0 & Rs!IDTipo
    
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
    
    Set ObjFunciones = Nothing
    Set Rs = Nothing
End Sub

Private Sub txtBusca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Dim strCriterio As String
        If Trim(txtBusca.Text) = "" Then Exit Sub
        
        If optBusca(0).Value = True Then strCriterio = " AND nombre LIKE '%?%' " & Trim(txtBusca.Text) & "%'"
        
        Actualizar strCriterio
        
        BotonesMantenimiento True
        
        If Rs.RecordCount = 0 Then
            MnuMensaje.Caption = "No se encontraron coincidencias"
            PopupMenu Mensaje, , Me.Width, 0
            BotonesMantenimiento False
        End If
        txtBusca.Text = ""
        
        fraBusca.Visible = False
    End If
End Sub









