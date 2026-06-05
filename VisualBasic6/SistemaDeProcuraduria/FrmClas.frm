VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmClase 
   Appearance      =   0  'Flat
   BackColor       =   &H80000004&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "-"
   ClientHeight    =   7275
   ClientLeft      =   2970
   ClientTop       =   1065
   ClientWidth     =   9495
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmClas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7275
   ScaleWidth      =   9495
   StartUpPosition =   2  'CenterScreen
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
      Height          =   1000
      Left            =   8625
      Picture         =   "FrmClas.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Seleccionar"
      Top             =   75
      Width           =   800
   End
   Begin VB.TextBox TxtNombre 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   810
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   75
      Width           =   7740
   End
   Begin VB.Frame FraBotones 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Left            =   75
      TabIndex        =   2
      Top             =   6075
      Width           =   9330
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
         Picture         =   "FrmClas.frx":1794
         Style           =   1  'Graphical
         TabIndex        =   12
         Tag             =   "Graba"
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
         Picture         =   "FrmClas.frx":345E
         Style           =   1  'Graphical
         TabIndex        =   11
         Tag             =   "Edita"
         ToolTipText     =   "Editar Cabecera del Expediente"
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
         Left            =   1725
         Picture         =   "FrmClas.frx":5128
         Style           =   1  'Graphical
         TabIndex        =   10
         Tag             =   "Edita"
         ToolTipText     =   "Revertir Operacion"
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
         Picture         =   "FrmClas.frx":6DF2
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdSalir 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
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
         Left            =   8475
         Picture         =   "FrmClas.frx":8ABC
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   330
         Left            =   5625
         TabIndex        =   7
         Top             =   225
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
         MouseIcon       =   "FrmClas.frx":9986
      End
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   150
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   600
      Visible         =   0   'False
      Width           =   420
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmClas.frx":B660
      Height          =   4905
      Left            =   75
      TabIndex        =   0
      Top             =   1125
      Width           =   9345
      _ExtentX        =   16484
      _ExtentY        =   8652
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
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
            LCID            =   10250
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
            LCID            =   10250
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         Locked          =   -1  'True
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label LblTabla 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblTipo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   5
      Top             =   300
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label LblTipo 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   4
      Top             =   75
      Width           =   675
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
Private Grabar As Integer
Private sSelecionar As String, sUpdate As String, sDelete As String, sInsert As String
Private sBusca As String, sConfirma As String
Private ObjFunciones As ClsFunciones
Private Rs As ADODB.Recordset

Private Sub Actualizar(Optional varCriterio As String = "")
    
    Dim ObjConexiones As New ClsConexion
    Set Rs = ObjConexiones.Consulta(ObjFunciones.Parametros(sSelecionar, varCriterio))
    
    Set DataGrid1.DataSource = Rs
    
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Caption = "Nombre"
    DataGrid1.Columns(1).Width = 8000
    DataGrid1.Columns(1).WrapText = True
    
End Sub

Public Sub Botonesvaropcion(Estado As Boolean)
    
    CmdEdita.Enabled = Estado: CmdElimina.Enabled = Estado
    BarraCursor.Buttons("adelante").Enabled = Estado
    BarraCursor.Buttons("adelanteuno").Enabled = Estado
    BarraCursor.Buttons("atras").Enabled = Estado
    BarraCursor.Buttons("atrasuno").Enabled = Estado
    
End Sub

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

Private Sub CmdCancela_Click()
    Grabar = 1
    Call Botonesvaropcion(True)
    Call BotonesGrabar(False)
    
    Call ObjFunciones.ActualizaObjeto(Me, True, True)
    DataGrid1.Enabled = True
    If Rs.RecordCount = 0 Then
        Call Botonesvaropcion(False)
    End If
    TxtNombre.SetFocus
End Sub

Private Sub CmdEdita_Click()
    
    
    Grabar = 2
    Call MoverCursor
    DataGrid1.Enabled = False
    Call Botonesvaropcion(False)
    Call BotonesGrabar(True)
    CmdEdita.Enabled = False
    TxtNombre.SetFocus
End Sub

Private Sub CmdElimina_Click()
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    Dim ObjConexion As New ClsConexion, varResultado As Integer, R As ADODB.Recordset, Resp
    If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
        Set R = ObjConexion.Consulta(ObjFunciones.Parametros(sConfirma, 0 & Rs!CODIGO))
        If R.RecordCount > 0 Then
            Resp = MsgBox("No se puede eliminar el registro porque esta asociado a otro registro", vbExclamation)
            Exit Sub
        End If
        varResultado = ObjConexion.Actualizacion(ObjFunciones.Parametros(sDelete, 0 & Rs!CODIGO))
        Call Actualizar
        Call Botonesvaropcion(True)
        Call BotonesGrabar(False)
        If Rs.RecordCount <= 0 Then
            Call Botonesvaropcion(False)
        End If
    End If
End Sub

Private Sub CmdEscoje_Click()
    
    If CmdEscoje.Visible = False Then Exit Sub
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    
    TConsulta.Pin = True
    TConsulta.ID = 0 & Rs!CODIGO
    TConsulta.Valor = " " & Rs!NOMBRE
    Unload Me
    Set FrmClase = Nothing
    
End Sub

Private Sub CmdGraba_Click()
    If Grabar = 1 Then
        If RegistroRepetido = True Then Exit Sub
    End If
    
    Dim Z As New ClsAccion
    
    Z.Accion(Trim(LblTabla.Caption)) = Grabar
    Z.Variable(Caracter, "nombre", True) = TxtNombre
    Z.Criterio = ObjFunciones.Parametros(" codigo = ?", Val(Trim(TxtCodigo.Text)))
    If Z.Ejecuta = True Then
        Call Actualizar("")
        DataGrid1.Enabled = True
        Call ObjFunciones.ActualizaObjeto(Me, True, True)
        TxtCodigo.Locked = True
        TxtNombre.SetFocus
        Grabar = 1
        Call BotonesGrabar(False)
        Call Botonesvaropcion(True)
    End If
    Set Z = Nothing
End Sub

Private Sub CmdSalir_Click()
    Unload Me
    Set FrmClase = Nothing
End Sub

Private Sub PosicionarControles()
    'DataGrid1.Height = Me.Height - 600
    'FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 100
End Sub

Private Sub DataGrid1_DblClick()
    CmdEscoje_Click
End Sub

Private Sub Form_Activate()
    If TxtNombre.Visible = True Then TxtNombre.SetFocus
    Call PTabla
    Call Actualizar("")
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
    Set ObjFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    
    Call ObjFunciones.ActualizaObjeto(Me, True, True)
    Call Botonesvaropcion(True)
    Call BotonesGrabar(False)
    
    
    
    BarraCursor.ImageList = FrmDibujos.Image16
    BarraCursor.Buttons("atras").Image = "atras"
    BarraCursor.Buttons("atrasuno").Image = "atrasuno"
    BarraCursor.Buttons("adelanteuno").Image = "adelanteuno"
    BarraCursor.Buttons("adelante").Image = "adelante"
    
    
    
    TConsulta.Pin = False
End Sub
Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    CmdCancela.Enabled = Estado
End Sub
Private Sub MoverCursor()
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    TxtCodigo.Text = "" & Rs!CODIGO
    TxtNombre.Text = "" & Rs!NOMBRE
End Sub

Private Sub PTabla()
    If TConsulta.Tabla = TblTipoExpediente Then
        sSelecionar = "SELECT codigo AS codigo, nombre AS nombre " & _
        "FROM Tipo WHERE codigo <> 0  ? ORDER BY nombre"
        sConfirma = "SELECT idtipo FROM Expediente WHERE idtipo = '?'"
        sDelete = "DELETE FROM Tipo WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Tipo de Expediente"
        LblTipo.Caption = "Tipo de Expediente"
        LblTabla.Caption = "TipoExpediente"
    ElseIf TConsulta.Tabla = TblMateria Then
        sSelecionar = "SELECT codigo AS codigo, nombre AS nombre " & _
        "FROM Materia WHERE codigo <> 0  ? ORDER BY nombre"
        sConfirma = "SELECT idmateria FROM Expediente WHERE idmateria = '?'"
        sDelete = "DELETE FROM Materia WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Materia"
        LblTipo.Caption = "Materia"
        LblTabla.Caption = "Materia"
    ElseIf TConsulta.Tabla = tblJuzgado Then
        sSelecionar = "SELECT codigo AS codigo, nombre AS nombre " & _
        "FROM Juzgado WHERE codigo <> 0  ? ORDER BY nombre"
        sConfirma = "SELECT idjuzgado FROM Expediente WHERE idjuzgado = '?'"
        sDelete = "DELETE FROM Juzgado WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Juzgado"
        LblTipo.Caption = "Juzgado"
        LblTabla.Caption = "Juzgado"
    ElseIf TConsulta.Tabla = TblFiscalia Then
        sSelecionar = "SELECT codigo AS codigo, nombre AS nombre " & _
        "FROM Fiscalia WHERE codigo <> 0  ? ORDER BY nombre"
        sConfirma = "SELECT idfiscalia FROM Expediente WHERE idfiscalia = '?'"
        sDelete = "DELETE FROM Fiscalia WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Fiscalia"
        LblTipo.Caption = "Físcalia"
        LblTabla.Caption = "Fiscalia"
    ElseIf TConsulta.Tabla = TblSala Then
        sSelecionar = "SELECT codigo AS codigo, nombre AS nombre " & _
        "FROM Sala WHERE codigo <> 0  ? ORDER BY nombre"
        sConfirma = "SELECT idsala FROM Expediente WHERE idsala = '?'"
        sDelete = "DELETE FROM Sala WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Sala"
        LblTipo.Caption = "Sala"
        LblTabla.Caption = "Sala"
    ElseIf TConsulta.Tabla = TblNaturaleza Then
        sSelecionar = "SELECT codigo AS codigo, nombre AS nombre " & _
        "FROM Naturaleza WHERE codigo <> 0  ? ORDER BY nombre"
        sConfirma = "SELECT idnaturaleza FROM Expediente WHERE idnaturaleza = '?'"
        sDelete = "DELETE FROM Naturaleza WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Naturaleza"
        LblTipo.Caption = "Naturaleza"
        LblTabla.Caption = "Naturaleza"
    ElseIf TConsulta.Tabla = TblEstado Then
        sSelecionar = "SELECT codigo AS codigo, nombre AS nombre " & _
        "FROM Estado WHERE codigo <> 0 ? ORDER BY nombre"
        sConfirma = "SELECT idestado FROM Expediente WHERE idestado = '?'"
        sDelete = "DELETE FROM Estado WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Estado"
        LblTipo.Caption = "Estado"
        LblTabla.Caption = "Estado"
    End If
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim Resp
    If Grabar = 2 Then
        Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
        If Resp = vbYes Then
            If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGraba_Click
        ElseIf Resp = vbCancel Then
            Cancel = True
            Exit Sub
        End If
    End If
    If Rs.State = adStateOpen Then Rs.Close
    Set ObjFunciones = Nothing
    Set Rs = Nothing
    
End Sub
Private Sub Form_Resize()
    Call PosicionarControles
End Sub
Private Sub TxtNombre_Change()
    If CmdEscoje.Visible = True And Grabar = 1 Then
        Call Actualizar(" AND nombre LIKE '%" & Replace(Trim(TxtNombre.Text), "'", "´", , -1) & "%'")
    End If
End Sub
Private Sub TxtNombre_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdEscoje_Click
    End If
End Sub

Function RegistroRepetido() As Boolean
    RegistroRepetido = False
    If Trim(TxtNombre.Text) = "" Then Exit Function
    Dim ObjConexiones As New ClsConexion
    Set Rs = ObjConexiones.Consulta(ObjFunciones.Parametros(sSelecionar, "  AND nombre LIKE '%?%'", UCase(Trim(TxtNombre.Text))))
    If Rs.RecordCount <> 0 Then
        RegistroRepetido = True
        'rs2.Find
        'Rs2.Find SQLParams("nombre LIKE '%?%'", UCase(Trim(TxtNombre.Text)))
    End If
End Function
