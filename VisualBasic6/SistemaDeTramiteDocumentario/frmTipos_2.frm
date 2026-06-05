VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmTipos 
   BackColor       =   &H00000000&
   Caption         =   "Form1"
   ClientHeight    =   7785
   ClientLeft      =   3855
   ClientTop       =   2010
   ClientWidth     =   9030
   Icon            =   "frmTipos_2.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7785
   ScaleWidth      =   9030
   Begin VB.CommandButton cmdCancelaSeleccion 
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
      Height          =   1185
      Left            =   8100
      Picture         =   "frmTipos_2.frx":038A
      Style           =   1  'Graphical
      TabIndex        =   12
      Tag             =   "Edita"
      ToolTipText     =   "Cancelar"
      Top             =   60
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton cmdEscoje 
      Appearance      =   0  'Flat
      Caption         =   "&Selecci"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1185
      Left            =   7200
      Picture         =   "frmTipos_2.frx":2054
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Seleccionar"
      Top             =   60
      Visible         =   0   'False
      Width           =   855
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
      Left            =   6180
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   8880
      Visible         =   0   'False
      Width           =   870
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1140
      Left            =   900
      MaxLength       =   150
      TabIndex        =   8
      Tag             =   "Dato"
      Top             =   60
      Width           =   6255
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
      Left            =   60
      TabIndex        =   0
      Top             =   6600
      Width           =   8880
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
         Left            =   2580
         Picture         =   "frmTipos_2.frx":2F1E
         Style           =   1  'Graphical
         TabIndex        =   5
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
         Left            =   8040
         Picture         =   "frmTipos_2.frx":4BE8
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Salir"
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
         Left            =   1740
         Picture         =   "frmTipos_2.frx":68B2
         Style           =   1  'Graphical
         TabIndex        =   3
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
         Picture         =   "frmTipos_2.frx":857C
         Style           =   1  'Graphical
         TabIndex        =   2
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
         Picture         =   "frmTipos_2.frx":A246
         Style           =   1  'Graphical
         TabIndex        =   1
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   60
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   330
         Left            =   4950
         TabIndex        =   6
         Top             =   450
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   582
         ButtonWidth     =   609
         ButtonHeight    =   582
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
         MouseIcon       =   "frmTipos_2.frx":BF10
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmTipos_2.frx":DBEA
      Height          =   5280
      Left            =   60
      TabIndex        =   7
      Top             =   1260
      Width           =   8910
      _ExtentX        =   15716
      _ExtentY        =   9313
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
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   30
      TabIndex        =   10
      Top             =   60
      Width           =   855
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MneuMensaje"
      End
   End
End
Attribute VB_Name = "FrmTipos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private objFunciones As ClsFunciones
Private Rs As ADODB.Recordset
Private bytAccion As Integer
Private sSelecionar As String, sUpdate As String, sDelete As String, sInsert As String
Private sBusca As String, sConfirma As String
Private m_EventsHandler As CEventsHandler  'Manejador de eventos
Private ETablaUsada As ETipoTabla
Private bolActualizo As Boolean
Public Property Set EventsHandler(v As CEventsHandler) 'Manejador de eventos
    Set m_EventsHandler = v
End Property
Private Sub BarraCursor_ButtonClick(ByVal Button As MSComctlLib.Button)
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

Private Sub Actualizar(Optional sCriterio As String = "")
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(objFunciones.Prm(sSelecionar, sCriterio))
    Set DataGrid1.DataSource = Rs
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Caption = "Nombre"
    DataGrid1.Columns(1).Width = 8000
End Sub

Public Sub BotonesMantenimiento(Estado As Boolean)
    
    CmdEdita.Enabled = Estado: CmdElimina.Enabled = Estado
    BarraCursor.Enabled = Estado
    
End Sub

Private Sub cmdCancelaSeleccion_Click()
    
    Dim arrArgumentos
    arrArgumentos = Array(ETablaUsada, "Hola")
    m_EventsHandler.Trigger Nothing, "Cancela", arrArgumentos
    Unload Me
    
End Sub

Private Sub CmdEdita_Click()
    
    bytAccion = 2
    Call MoverCursor
    DataGrid1.Enabled = False
    TxtCodigo.Locked = True
    Call BotonesMantenimiento(False)
    Call BotonesbytAccion(True)
    CmdEdita.Enabled = False
    TxtNombre.SetFocus
    
End Sub

Private Sub CmdElimina_Click()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
        
        Dim Rc As New ADODB.Recordset, objConexion As ClsConexion
        Set objConexion = New ClsConexion
        Set Rc = objConexion.Consulta( _
        objFunciones.Prm(sConfirma, 0 & Rs!Codigo))
        
        If Rc.RecordCount > 0 Then
            MsgBox ("No se puede eliminar el registro porque esta asociado a otro registro")
            Exit Sub
        End If
        
        objConexion.Actualizacion ( _
        objFunciones.Prm(sDelete, 0 & Rs!Codigo))
        
        Call Actualizar
        Call BotonesMantenimiento(True)
        Call BotonesbytAccion(False)
        
        If Rs.RecordCount <= 0 Then
            Call BotonesMantenimiento(False)
        End If
        bolActualizo = True
        Set objConexion = Nothing
        Set Rc = Nothing
    End If
    
End Sub

Private Sub CmdEscoje_Click()
    
    If cmdEscoje.Visible = False Then Exit Sub
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    
    Dim arrArgumentos
    
    arrArgumentos = Array(Rs!Codigo, Rs!Nombre)
    If ETablaUsada = Causa Then
        m_EventsHandler.Trigger Nothing, "AsignandoCausa", arrArgumentos
    ElseIf ETablaUsada = Sede Then
        m_EventsHandler.Trigger Nothing, "AsignandoSede", arrArgumentos
    End If
    
    Unload Me
    
    
End Sub

Private Sub CmdGraba_Click()
    If Trim(TxtNombre.Text) = "" Then
        MsgBox ("Por favor Ingrese Nombre")
        TxtNombre.SetFocus
        Exit Sub
    End If
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    If bytAccion = 1 Then
        objConexion.Actualizacion ( _
        objFunciones.Prm(sInsert, UCase(Trim(TxtNombre.Text))))
    ElseIf bytAccion = 2 Then
        objConexion.Actualizacion ( _
        objFunciones.Prm(sUpdate, UCase(Trim(TxtNombre.Text)), Val(TxtCodigo.Text)))
    End If
    
    Set objConexion = Nothing
    
    Call Actualizar
    
    DataGrid1.Enabled = True
    
    objFunciones.ActualizaObjeto Me, True, True
    
    TxtNombre.SetFocus
    bolActualizo = True
    bytAccion = 1
    
    Call BotonesbytAccion(False)
    Call BotonesMantenimiento(True)

    
End Sub

Private Sub CmdCancela_Click()
    bytAccion = 1
    Call BotonesMantenimiento(True)
    Call BotonesbytAccion(False)
    objFunciones.ActualizaObjeto Me, True, True
    DataGrid1.Enabled = True
    If Rs.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
    TxtNombre.SetFocus
End Sub

Private Sub CmdSale_Click()
    Dim arrArgumentos
    arrArgumentos = Array(ETablaUsada, bolActualizo)
    m_EventsHandler.Trigger Nothing, "Salir", arrArgumentos
    Unload Me
End Sub

Private Sub DataGrid1_DblClick()
    CmdEscoje_Click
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
    
    Set objFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    Set m_EventsHandler = New CEventsHandler
    
    Call BotonesMantenimiento(True)
    Call BotonesbytAccion(False)
    
    objFunciones.ActualizaObjeto Me, True, True
    objFunciones.QuitarMenuFormulario (Me.hwnd)
    bolActualizo = False
    bytAccion = 1
End Sub

Private Sub BotonesbytAccion(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    CmdCancela.Enabled = Estado
End Sub

Private Sub MoverCursor()
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    TxtCodigo.Text = "" & Rs!Codigo
    TxtNombre.Text = "" & Rs!Nombre
End Sub

Public Sub ActualizaTabla(TipoTabla As ETipoTabla, Optional bolSeleccion As Boolean = False)
    Seleccion bolSeleccion
    
    If TipoTabla = Cargo Then
        
        sSelecionar = "SELECT codigo AS codigo, nombre AS nombre FROM Cargo " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO Cargo (nombre) VALUES ('?') "
        sUpdate = "UPDATE Cargo SET nombre = '?' WHERE codigo = ?"
        sConfirma = "SELECT idcargo FROM Personal WHERE idcargo = '?'"
        sDelete = "DELETE FROM Cargo WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Cargos"
        
    ElseIf TipoTabla = Contrato Then
        sSelecionar = "SELECT codigo AS codigo, nombre FROM Contrato " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO Contrato (nombre) VALUES ('?') "
        sUpdate = "UPDATE Contrato SET nombre = '?' WHERE codigo = ?"
        sConfirma = "SELECT codigo FROM Personal WHERE  idcontrato = '?'"
        sDelete = "DELETE FROM Contrato WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Tipos de Contrato"
        
    ElseIf TipoTabla = Telefono Then
        sSelecionar = "SELECT codigo AS codigo, nombre FROM TipoTelefono " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO TipoTelefono (nombre) VALUES ('?') "
        sUpdate = "UPDATE TipoTelefono SET nombre = '?' WHERE codigo = ?"
        sConfirma = "SELECT codigo FROM Telefono WHERE idtipo = '?'"
        sDelete = "DELETE FROM TipoTelefono WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Tipos de Telefono"
        
    ElseIf TipoTabla = EstadoCivil Then
        sSelecionar = "SELECT codigo AS codigo, nombre FROM EstadoCivil " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO EstadoCivil (nombre) VALUES ('?') "
        sUpdate = "UPDATE EstadoCivil SET nombre = '?' WHERE codigo = ?"
        sConfirma = "SELECT codigo FROM Personal WHERE idestadocivil = '?'"
        sDelete = "DELETE FROM EstadoCivil WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Tipos de Estado Civil"
        
    ElseIf TipoTabla = Profesion Then
        sSelecionar = "SELECT codigo AS codigo, nombre FROM Profesion " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO Profesion (nombre) VALUES ('?') "
        sUpdate = "UPDATE Profesion SET nombre = '?' WHERE codigo = ?"
        sConfirma = "SELECT codigo FROM Personal WHERE idprofesion = '?'"
        sDelete = "DELETE FROM Profesion WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Profesiones"
        
        'Otros
    ElseIf TipoTabla = TipoDocumento Then
        sSelecionar = "SELECT codigo AS codigo, nombre FROM TipoDocumento " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO TipoDocumento (nombre) VALUES ('?') "
        sUpdate = "UPDATE TipoDocumento SET nombre = '?' WHERE codigo = ?"
        sConfirma = "Select codigo FROM Documento Where idtipo = '?'"
        sDelete = "Delete * From TipoDocumento Where codigo = ?"
        sBusca = " AND nombre Like '%?%' "
        Me.Caption = "Tipo de Documento"
        
    ElseIf TipoTabla = TipoMateria Then
        sSelecionar = "SELECT codigo, nombre FROM TipoMateria " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO TipoMateria (nombre) VALUES ('?') "
        sUpdate = "UPDATE TipoMateria SET nombre = '?' WHERE codigo = ?"
        sConfirma = "Select codigo FROM Expediente Where idmateria = '?'"
        sDelete = "Delete * From TipoMateria Where codigo = ?"
        sBusca = " AND nombre Like '%?%' "
        Me.Caption = "Tipo de Materia"
        
    ElseIf TipoTabla = Procedencia Then
        sSelecionar = "SELECT codigo, nombre FROM Procedencia " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO Procedencia (nombre) VALUES ('?') "
        sUpdate = "UPDATE Procedencia SET nombre = '?' WHERE codigo = ?"
        sConfirma = "Select codigo FROM Expediente Where idprocedencia = '?'"
        sDelete = "Delete * From Procedencia Where codigo = ?"
        sBusca = " AND nombre Like '%?%' "
        Me.Caption = "Procedencia"
        
    ElseIf TipoTabla = Privilegio Then
        sSelecionar = "SELECT codigo, nombre FROM Privilegio " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO Privilegio (nombre) VALUES ('?') "
        sUpdate = "UPDATE Privilegio SET nombre = '?' WHERE codigo = ?"
        'sConfirma = "Select codigo FROM Expediente Where idprocedencia = '?'"
        sDelete = "Delete * From Privilegio Where codigo = ?"
        sBusca = " AND nombre Like '%?%' "
        Me.Caption = "Privilegio"
        
    ElseIf TipoTabla = Estado Then
        sSelecionar = "SELECT codigo, nombre FROM Estado " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO Estado (nombre) VALUES ('?') "
        sUpdate = "UPDATE Estado SET nombre = '?' WHERE codigo = ?"
        sConfirma = "Select codigo FROM Expediente Where idestado = '?'"
        sDelete = "Delete * From Estado Where codigo = ?"
        sBusca = " AND nombre Like '%?%' "
        Me.Caption = "Tipos de Estado"
        
    ElseIf TipoTabla = TipoDocumentoGenerado Then
        sSelecionar = "SELECT codigo, nombre FROM TipoDocumentoGenerado " & _
        "WHERE codigo <> 0 ? ORDER BY nombre"
        sInsert = "?INSERT INTO TipoDocumentoGenerado (nombre) VALUES ('?') "
        sUpdate = "UPDATE TipoDocumentoGenerado SET nombre = '?' WHERE codigo = ?"
        sConfirma = "Select codigo FROM Generados Where idtipo = '?'"
        sDelete = "Delete * From TipoDocumentoGenerado Where codigo = ?"
        sBusca = " AND nombre Like '%?%' "
        Me.Caption = "Tipos de Documento Generado"
                
    End If
    
    ETablaUsada = TipoTabla
    
    Call Actualizar
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If bytAccion = 2 Then
        Dim Resp
        Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
        If Resp = vbYes Then
            If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGraba_Click
        ElseIf Resp = vbCancel Then
            Cancel = True
            Exit Sub
        End If
    End If
    
    Set objFunciones = Nothing
    Set Rs = Nothing
    
End Sub

Private Sub TxtNombre_Change()
    If cmdEscoje.Visible = True And bytAccion = 1 Then
        Call Actualizar(" AND nombre LIKE '%" & Replace(UCase(Trim(TxtNombre.Text)), "'", "´", , -1) & "%'")
    End If
End Sub

Private Sub Seleccion(Optional bolVisible As Boolean = False)
    
    cmdEscoje.Visible = bolVisible
    cmdCancelaSeleccion.Visible = bolVisible
    If bolVisible = False Then
        TxtNombre.Move 900, 60, Me.Width - (900 + 100)
        FraBotones.Visible = True
        DataGrid1.Move 0, 1260, Me.Width - 120, Me.Height - (1260 + FraBotones.Height + 450)
        
    ElseIf bolVisible = True Then
        TxtNombre.Move 900, 60, Me.Width - (900 + cmdEscoje.Width + cmdCancelaSeleccion.Width + 200)
        FraBotones.Visible = False
        DataGrid1.Move 0, 1260, Me.Width - 120, Me.Height - (1260 + 400)
    End If
    
    
End Sub

