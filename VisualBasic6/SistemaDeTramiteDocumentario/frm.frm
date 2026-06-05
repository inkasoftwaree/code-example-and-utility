VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmTipos_2 
   BackColor       =   &H00000000&
   Caption         =   "Form1"
   ClientHeight    =   8040
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9060
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frm.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8040
   ScaleWidth      =   9060
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdPrivilegio 
      Appearance      =   0  'Flat
      Caption         =   "&Privile"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   75
      Picture         =   "frm.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   11
      TabStop         =   0   'False
      ToolTipText     =   "Privilegios"
      Top             =   375
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.CommandButton CmdEscoje 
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
      Left            =   8100
      Picture         =   "frm.frx":08D6
      Style           =   1  'Graphical
      TabIndex        =   9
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
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   8880
      Visible         =   0   'False
      Width           =   870
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   1140
      Left            =   900
      MaxLength       =   150
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   60
      Width           =   8070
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
      ForeColor       =   &H00000000&
      Height          =   1140
      Left            =   75
      TabIndex        =   0
      Top             =   6825
      Width           =   8865
      Begin VB.CommandButton CmdSale 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Sale"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   7950
         Picture         =   "frm.frx":17A0
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Salir"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdElimina 
         Appearance      =   0  'Flat
         Caption         =   "Eliminar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   2580
         Picture         =   "frm.frx":346A
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar registro"
         Top             =   70
         Width           =   800
      End
      Begin VB.CommandButton CmdCancela 
         Appearance      =   0  'Flat
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   1740
         Picture         =   "frm.frx":5134
         Style           =   1  'Graphical
         TabIndex        =   3
         Tag             =   "Edita"
         ToolTipText     =   "Cancelar"
         Top             =   70
         Width           =   800
      End
      Begin VB.CommandButton CmdEdita 
         Appearance      =   0  'Flat
         Caption         =   "E&ditar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   900
         Picture         =   "frm.frx":6DFE
         Style           =   1  'Graphical
         TabIndex        =   2
         Tag             =   "Edita"
         ToolTipText     =   "Editar"
         Top             =   70
         Width           =   800
      End
      Begin VB.CommandButton CmdGraba 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   75
         Picture         =   "frm.frx":8AC8
         Style           =   1  'Graphical
         TabIndex        =   1
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   70
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   360
         Left            =   5100
         TabIndex        =   12
         Top             =   375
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
         MouseIcon       =   "frm.frx":A792
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frm.frx":C46C
      Height          =   5520
      Left            =   60
      TabIndex        =   5
      Top             =   1260
      Width           =   8910
      _ExtentX        =   15716
      _ExtentY        =   9737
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
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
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
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   75
      TabIndex        =   8
      Top             =   60
      Width           =   780
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MneuMensaje"
      End
   End
End
Attribute VB_Name = "FrmTipos_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private objFunciones As ClsFunciones
Private Rs As ADODB.Recordset

Private bytAccion As Byte, intNombreTabla As Integer, bolActualizo As Boolean
Private sqlSelecionar As String, sqlUpdate As String, sqlDelete As String, sqlInsert As String
Private sqlBusca As String, sqlConfirma As String

Public Enum ETipoTabla_2
    TipoDocumento
    Cargo
    materia
    Procedencia
    Privilegio
    Estado
    TipoDocumentoGenerado
End Enum

Private Sub BarraCursor_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "atras":
        On Error Resume Next
        If Rs.BOF = True Then mnuMensaje.Caption = "No existen registros": PopupMenu mensaje Else Rs.MoveFirst
        On Error GoTo 0
    Case "atrasuno":
        On Error Resume Next
        Rs.Move -1
        If Rs.BOF = True Then Rs.Move 1: mnuMensaje.Caption = "Llego al principio del fichero": PopupMenu mensaje
        On Error GoTo 0
    Case "adelante":
        On Error Resume Next
        If Rs.EOF = True Then mnuMensaje.Caption = "No existen registros": PopupMenu mensaje Else Rs.MoveLast
        On Error GoTo 0
    Case "adelanteuno":
        On Error Resume Next
        Rs.Move 1
        If Rs.EOF = True Then Rs.Move -1:  mnuMensaje.Caption = "Llego al final del fichero": PopupMenu mensaje
        On Error GoTo 0
    End Select
End Sub

Private Sub Actualizar(Optional strCriterio As String = "")
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(objFunciones.Parametros(sqlSelecionar, strCriterio))
    Set DataGrid1.DataSource = Rs
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Caption = "Nombre"
    DataGrid1.Columns(1).Width = 8000
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)
    
    CmdEdita.Enabled = Estado: CmdElimina.Enabled = Estado
    
    
    BarraCursor.Enabled = Estado
    
    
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
    If MsgBox("¿Seguro(a) desea eliminar el Registro?", vbQuestion + 4) = 6 Then
        
        
        
        'Pregunta al eliminar
        
        Dim Rc As New ADODB.Recordset, objConexion As ClsConexion
        Set objConexion = New ClsConexion
        Set Rc = objConexion.Consulta( _
        objFunciones.Parametros(sqlConfirma, 0 & Rs!Codigo))
        
        If Rc.RecordCount > 0 Then
            MsgBox ("No se puede eliminar el registro porque esta asociado a otro registro")
            Exit Sub
        End If
        
        objConexion.Actualizacion ( _
        objFunciones.Parametros(sqlDelete, 0 & Rs!Codigo))
        
        Call Actualizar
        Call BotonesMantenimiento(True)
        Call BotonesbytAccion(False)
        
        If Rs.RecordCount <= 0 Then
            Call BotonesMantenimiento(False)
        End If
        
    End If
    
End Sub

Private Sub CmdEscoje_Click()
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    
    Unload Me
    Set FrmTipos_2 = Nothing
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
        objFunciones.Parametros(sqlInsert, UCase(Trim(TxtNombre.Text))))
    ElseIf bytAccion = 2 Then
        objConexion.Actualizacion ( _
        objFunciones.Parametros(sqlUpdate, UCase(Trim(TxtNombre.Text)), Val(TxtCodigo.Text)))
    End If
    
    Set objConexion = Nothing
    
    Call Actualizar
    
    DataGrid1.Enabled = True
    
    objFunciones.ActualizaObjeto Me, True, True
    
    TxtNombre.SetFocus
    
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

Private Sub cmdPrivilegio_Click()
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    
    Dim FrmPrivilegio As FrmPrivilegio
    Set FrmPrivilegio = New FrmPrivilegio
    FrmPrivilegio.MoverCursor (0 & Rs!Codigo)
    FrmPrivilegio.Show vbModal
    
End Sub

Private Sub CmdSale_Click()
    Unload Me
    Set FrmTipos_2 = Nothing
End Sub

Private Sub DataGrid1_DblClick()
   If CmdEscoje.Visible = False Then Exit Sub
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
    
    
    
    Call BotonesMantenimiento(True)
    Call BotonesbytAccion(False)
    
    BarraCursor.ImageList = FrmDibujos.Image16
    BarraCursor.Buttons("atras").Image = "atras"
    BarraCursor.Buttons("adelante").Image = "adelante"
    BarraCursor.Buttons("atrasuno").Image = "atrasuno"
    BarraCursor.Buttons("adelanteuno").Image = "adelanteuno"
    
    objFunciones.ActualizaObjeto Me, True, True
    objFunciones.QuitarMenuFormulario (Me.hwnd)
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

Public Sub Tabla(ByRef NombreTabla As ETipoTabla_2)
    
    Dim arrTabla
    Dim arrID
    Dim arrTablaAsociada
    Dim arrTitulo
    arrTabla = Array(" TipoDocumento ", " TipoCargo ", " TipoMateria ", " Procedencia ", " Privilegio ", " Estado ", " TipoDocGenerado ")
    arrID = Array(" idtipo ", " idcargo ", " idMateria ", " idProcedencia ", " idprivilegio ", " idestadoescrito ", " idtipo ")
    arrTablaAsociada = Array(" Documento  ", " Personal ", " Expediente ", " Expediente ", " Personal ", " Documento ", " Generados ")
    arrTitulo = Array("Tipos de Documento ", "Tipos de Cargo ", "Tipos de Materia", "Procedencias", "Privilegios", "Tipo de Estado ", " Tipos de documentos generados ")
    
    sqlSelecionar = "SELECT codigo AS codigo, nombre FROM " & arrTabla(NombreTabla) & _
    "WHERE codigo <> 0 ? ORDER BY nombre"
    sqlInsert = "INSERT INTO " & arrTabla(NombreTabla) & " (nombre) VALUES ('?') "
    sqlUpdate = "UPDATE " & arrTabla(NombreTabla) & " SET nombre = '?' WHERE codigo = ?"
    sqlConfirma = "SELECT " & arrID(NombreTabla) & " FROM " & arrTablaAsociada(NombreTabla) & " WHERE " & arrID(NombreTabla) & " = ?"
    sqlDelete = "DELETE FROM " & arrTabla(NombreTabla) & " WHERE codigo = ?"
    sqlBusca = " AND nombre LIKE '%?%'"
    
    Me.Caption = arrTitulo(NombreTabla)
    
    intNombreTabla = NombreTabla
    
    If NombreTabla = Privilegio Then
        cmdPrivilegio.Visible = True
    End If
    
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
    If CmdEscoje.Visible = True And bytAccion = 1 Then
        Call Actualizar(" AND nombre LIKE '%" & Replace(Trim(TxtNombre.Text), "'", "´", , -1) & "%'")
    End If
End Sub
