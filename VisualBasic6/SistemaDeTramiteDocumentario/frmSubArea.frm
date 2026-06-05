VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmSubArea 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SubArea"
   ClientHeight    =   8070
   ClientLeft      =   2355
   ClientTop       =   1995
   ClientWidth     =   11190
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   11.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSubArea.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8070
   ScaleWidth      =   11190
   Begin Documento.cCbo cboArea 
      Height          =   375
      Left            =   90
      TabIndex        =   14
      Top             =   405
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   661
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
   Begin VB.TextBox txtSigla 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   9750
      MaxLength       =   4
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   1500
      Width           =   1320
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
      TabIndex        =   2
      Top             =   6825
      Width           =   11040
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
         Left            =   10200
         Picture         =   "frmSubArea.frx":000C
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Salir"
         Top             =   75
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
         Picture         =   "frmSubArea.frx":1CD6
         Style           =   1  'Graphical
         TabIndex        =   6
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   45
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
         Picture         =   "frmSubArea.frx":39A0
         Style           =   1  'Graphical
         TabIndex        =   5
         Tag             =   "Edita"
         ToolTipText     =   "Editar"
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
         Picture         =   "frmSubArea.frx":566A
         Style           =   1  'Graphical
         TabIndex        =   4
         Tag             =   "Edita"
         ToolTipText     =   "Cancelar"
         Top             =   70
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
         Picture         =   "frmSubArea.frx":7334
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar"
         Top             =   70
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   360
         Left            =   5100
         TabIndex        =   8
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
         MouseIcon       =   "frmSubArea.frx":8FFE
      End
   End
   Begin VB.TextBox txtNombre 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   765
      Left            =   75
      MaxLength       =   150
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   1125
      Width           =   9570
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
      Left            =   10275
      TabIndex        =   0
      Tag             =   "Dato"
      Top             =   0
      Visible         =   0   'False
      Width           =   870
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmSubArea.frx":ACD8
      Height          =   4770
      Left            =   75
      TabIndex        =   10
      Top             =   2025
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   8414
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   37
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
   Begin VB.Label Sigla 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Sigla"
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   9750
      TabIndex        =   13
      Top             =   1125
      Width           =   780
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Area"
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   105
      TabIndex        =   12
      Top             =   75
      Width           =   1605
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Area"
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   75
      TabIndex        =   11
      Top             =   825
      Width           =   2430
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu mnuMensaje 
         Caption         =   "mnuMensaje"
      End
   End
End
Attribute VB_Name = "frmSubArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit
Private objFunciones As ClsFunciones
Private Rs As ADODB.Recordset
Private bytAccion As Byte, intNombreTabla As Integer, bolActualizo As Boolean

Private strSql As String
Private bolAtivo As Boolean

Private Sub BarraCursor_ButtonClick(ByVal Button As MSComctlLib.Button)
    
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
    
    strSql = "Select TipoArea.codigo AS codigo, " & _
    "TipoArea.idarea As idarea, Area.nombre As area, " & _
    "TipoArea.nombre As nombre, TipoArea.sigla As sigla " & _
    "From TipoArea " & _
    "Left Join Area On TipoArea.idarea = Area.codigo " & _
    "Where TipoArea.codigo <> 0 ? Order By TipoArea.nombre"
    
    Set Rs = objConexion.Consulta(objFunciones.Prm(strSql, strCriterio))
    
    Set DataGrid1.DataSource = Rs
    
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Width = 0
    
    DataGrid1.Columns(2).Caption = "Area"
    DataGrid1.Columns(2).Width = 4500
    DataGrid1.Columns(2).WrapText = True
    
    DataGrid1.Columns(3).Caption = "Unidad Organica"
    DataGrid1.Columns(3).Width = 5000
    DataGrid1.Columns(3).WrapText = True
    
    DataGrid1.Columns(4).Caption = "Sigla"
    DataGrid1.Columns(4).Width = 900
    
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
    txtNombre.SetFocus
    
End Sub

Private Sub CmdElimina_Click()
    
    If Rs.State = adStateClosed Then Exit Sub
    
    If Rs.RecordCount = 0 Then Exit Sub
    
    If MsgBox("¿Seguro desea eliminar el Registro?", vbQuestion + 4) = 6 Then
        
        'Pregunta al eliminar
        
        Dim Rc As New ADODB.Recordset, objConexion As ClsConexion
        
        Set objConexion = New ClsConexion
        
        strSql = "SELECT codigo FROM Personal WHERE idsubarea = ?"
        
        Set Rc = objConexion.Consulta( _
        objFunciones.Prm(strSql, 0 & Rs!Codigo))
        
        If Rc.RecordCount > 0 Then
            MsgBox ("No se puede eliminar el registro porque esta asociado a otro registro")
            Exit Sub
        End If
        
        strSql = "DELETE FROM TipoArea WHERE codigo = ?"
        
        objConexion.Actualizacion ( _
        objFunciones.Prm(strSql, 0 & Rs!Codigo))
        
        Call Actualizar
        Call BotonesMantenimiento(True)
        Call BotonesbytAccion(False)
        
        If Rs.RecordCount <= 0 Then
            Call BotonesMantenimiento(False)
        End If
        
    End If
    
End Sub

Private Sub CmdGraba_Click()
    
    If cboArea.Codigo = 0 Then
        MsgBox ("Por favor Ingrese Area")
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
        
        strSql = "?INSERT INTO TipoArea (idarea, nombre, sigla) VALUES (?,'?','?')"
        objConexion.Actualizacion ( _
        objFunciones.Prm(strSql, cboArea.Codigo, UCase(Trim(txtNombre.Text)), UCase(Trim$(txtSigla.Text))))
        
    ElseIf bytAccion = 2 Then
        
        
        strSql = "UPDATE TipoArea SET idarea = ?, nombre = '?', sigla = '?' " & _
        "WHERE codigo = ?"
        
        objConexion.Actualizacion ( _
        objFunciones.Prm(strSql, cboArea.Codigo, _
        UCase(Trim(txtNombre.Text)), UCase(Trim$(txtSigla.Text)), Val(TxtCodigo.Text)))
        
    End If
    
    Set objConexion = Nothing
    
    Call Actualizar
    
    DataGrid1.Enabled = True
    
    objFunciones.ActualizaObjeto Me, True, True
    
    cboArea.Codigo = 0
    txtNombre.SetFocus
    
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
    cboArea.Codigo = 0
    txtNombre.SetFocus
    
    
End Sub
Private Sub CmdSale_Click()
    Unload Me
    Set frmSubArea = Nothing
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
    
    bolAtivo = False
    Set objFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    
    cboArea.EjecutaConsulta (comboArea)
    cboArea.Ancho 300
    txtSigla.MaxLength = 4
    
    Call Actualizar
    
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
    
    bolAtivo = True
    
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
    cboArea.Codigo = 0 & Rs!IDarea
    txtNombre.Text = "" & Rs!Nombre
    txtSigla.Text = "" & Rs!Sigla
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

