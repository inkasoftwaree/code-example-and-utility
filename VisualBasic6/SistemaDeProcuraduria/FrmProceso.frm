VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form sss 
   Caption         =   "Proceso"
   ClientHeight    =   6075
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7170
   Icon            =   "FrmProceso.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6075
   ScaleWidth      =   7170
   StartUpPosition =   2  'CenterScreen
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
      TabIndex        =   7
      Top             =   4875
      Width           =   6930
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
         Left            =   6000
         Picture         =   "FrmProceso.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdEliminar 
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
         Picture         =   "FrmProceso.frx":1794
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdRevertir 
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
         Picture         =   "FrmProceso.frx":345E
         Style           =   1  'Graphical
         TabIndex        =   10
         Tag             =   "Edita"
         ToolTipText     =   "Revertir Operacion"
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
         Picture         =   "FrmProceso.frx":5128
         Style           =   1  'Graphical
         TabIndex        =   9
         Tag             =   "Edita"
         ToolTipText     =   "Editar Cabecera del Expediente"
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
         Picture         =   "FrmProceso.frx":6DF2
         Style           =   1  'Graphical
         TabIndex        =   8
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   75
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   330
         Left            =   3750
         TabIndex        =   13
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
         MouseIcon       =   "FrmProceso.frx":8ABC
      End
   End
   Begin VB.Frame FraVista 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000B&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3540
      TabIndex        =   6
      Top             =   0
      Width           =   255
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
      Height          =   240
      Left            =   6075
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   0
      Visible         =   0   'False
      Width           =   870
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
      Height          =   375
      Left            =   2040
      TabIndex        =   0
      Tag             =   "Dato"
      Top             =   300
      Width           =   5055
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmProceso.frx":A796
      Height          =   4080
      Left            =   60
      TabIndex        =   2
      Top             =   720
      Width           =   7005
      _ExtentX        =   12356
      _ExtentY        =   7197
      _Version        =   393216
      AllowUpdate     =   -1  'True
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
   Begin VB.Label LblNaturaleza_ID 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   75
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   300
      Width           =   1905
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Naturaleza"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   60
      TabIndex        =   4
      Top             =   0
      Width           =   915
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Proceso"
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
      Height          =   210
      Left            =   2040
      TabIndex        =   3
      Top             =   0
      Width           =   855
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Manesaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMesanje"
      End
   End
End
Attribute VB_Name = "sss"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Grabar As Integer
Private sSelecionar As String, sUpdate As String, sDelete As String, sInsert As String
Private sBusca As String, sConfirma As String
Private objFunciones As ClsFunciones
Private Rs As ADODB.Recordset



Private Sub Actualizar(Optional sCriterio As String = "")
    Dim objConexiones As New ClsConexion
    Set Rs = objConexiones.Consulta( _
    objFunciones.Parametros(sSelecionar, sCriterio _
    ) _
    )
    
    Set DataGrid1.DataSource = Rs
    DataGrid1.Columns(0).Width = 2500
    DataGrid1.Columns(0).Caption = "Naturaleza"
    
    DataGrid1.Columns(1).Width = 4000
    DataGrid1.Columns(1).Caption = "Proceso"
    
    DataGrid1.Columns(2).Width = 0
    DataGrid1.Columns(3).Width = 0
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)
    
    CmdEdita.Enabled = Estado: CmdEliminar.Enabled = Estado
    
    BarraCursor.Buttons("adelante").Enabled = Estado
    BarraCursor.Buttons("adelanteuno").Enabled = Estado
    BarraCursor.Buttons("atras").Enabled = Estado
    BarraCursor.Buttons("atrasuno").Enabled = Estado
    
    
    
End Sub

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

Private Sub CmdEdita_Click()
    Grabar = 2
    Call MoverCursor
    DataGrid1.Enabled = False
    Call BotonesMantenimiento(False)
    Call BotonesGrabar(True)
    CmdEdita.Enabled = False
    txtNombre.SetFocus
    
End Sub

Private Sub CmdEliminar_Click()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    Dim Resp
    If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
        
        Dim objConexiones As New ClsConexion, r As ADODB.Recordset, varResultado
        Set r = objConexiones.Consulta( _
        objFunciones.Parametros(sConfirma, 0 & Rs!Codigo) _
        )
        If r.RecordCount > 0 Then
            Resp = MsgBox("No se puede eliminar el registro porque esta asociado a otro registro", vbExclamation)
            Exit Sub
        End If
        
        varResultado = objConexiones.Actualizacion( _
        objFunciones.Parametros(sDelete, 0 & Rs!Codigo) _
        )
        
        Call Actualizar
        Call BotonesMantenimiento(True)
        Call BotonesGrabar(False)
        
        If Rs.RecordCount <= 0 Then
            Call BotonesMantenimiento(False)
        End If
    End If
    
End Sub

Private Sub CmdGraba_Click()
    
    Dim Z As New ClsAccion
    
    Z.Accion("Proceso") = Grabar
    Z.Variable(Numerico, "idnaturaleza", True) = LblNaturaleza_ID
    Z.Variable(Caracter, "nombre", True) = txtNombre
    Z.Criterio = objFunciones.Parametros(" codigo = '?'", Val(Trim(TxtCodigo.Text)))
    If Z.Ejecuta = True Then
        Call Actualizar("")
        DataGrid1.Enabled = True
        Call objFunciones.ActualizaObjeto(Me, True, True)
        TxtCodigo.Locked = True
        txtNombre.SetFocus
        Grabar = 1
        Call BotonesGrabar(False)
        Call BotonesMantenimiento(True)
    End If
    
    
End Sub

Private Sub CmdRevertir_Click()
    Grabar = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    Call MoverCursor
    Call objFunciones.ActualizaObjeto(Me, True, True)
    DataGrid1.Enabled = True
    If Rs.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
    txtNombre.SetFocus
    
End Sub
Private Sub CmdSalir_Click()
    Unload Me
    Set FrmClase = Nothing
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
    Grabar = 1
    Set objFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    Call objFunciones.ActualizaObjeto(Me, True, True)
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    
    Call PTabla
    Call Actualizar("")
    
    BarraCursor.ImageList = FrmDibujos.Image16
    BarraCursor.Buttons("atras").Image = "atras"
    BarraCursor.Buttons("atrasuno").Image = "atrasuno"
    BarraCursor.Buttons("adelanteuno").Image = "adelanteuno"
    BarraCursor.Buttons("adelante").Image = "adelante"
    objFunciones.QuitarMenuFormulario (Me.hwnd)
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub
Private Sub MoverCursor()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    LblNaturaleza_ID.Tag = "" & Rs!idnaturaleza
    LblNaturaleza_ID.Caption = " " & Rs!Naturaleza
    LblNaturaleza_ID.ToolTipText = "" & Rs!Naturaleza
    TxtCodigo.Text = "" & Rs!Codigo
    txtNombre.Text = "" & Rs!Proceso
    
    
End Sub


Private Sub PTabla()
    
    If TConsulta.Tabla = tblProceso Then
        
        sSelecionar = "SELECT Naturaleza.nombre AS naturaleza, Proceso.nombre AS proceso,  " & _
        "Proceso.codigo AS codigo, Proceso.idnaturaleza AS idnaturaleza " & _
        "FROM Proceso " & _
        "LEFT JOIN Naturaleza ON Proceso.idnaturaleza = Naturaleza.codigo " & _
        "WHERE Proceso.codigo <> 0 ? ORDER BY Naturaleza.nombre, Proceso.nombre"
        sConfirma = "SELECT idproceso FROM Expediente WHERE idproceso = '?'"
        sDelete = "DELETE FROM Proceso WHERE codigo = ?"
        sBusca = " AND nombre LIKE '%?%' "
        Me.Caption = "Proceso"
        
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
    Set objFunciones = Nothing
    
End Sub

Private Sub Form_Resize()
    Call PosicionarControles
End Sub

Private Sub LblNaturaleza_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 1 Then
        TConsulta.Pin = False
        TConsulta.IDDefecto = Val(Trim(LblNaturaleza_ID.Tag))
        TConsulta.ValorDefecto = Trim(LblNaturaleza_ID.Caption)
        TConsulta.ID = Val(Trim(LblNaturaleza_ID.Tag))
        TConsulta.Tabla = tblNaturaleza
        FrmEscojer.Show vbModal
        If TConsulta.Pin = True Then
            LblNaturaleza_ID.Tag = TConsulta.ID
            LblNaturaleza_ID.Caption = "" & TConsulta.Valor
            LblNaturaleza_ID.ToolTipText = TConsulta.Valor
        End If
    Else
        LblNaturaleza_ID.Caption = ""
        LblNaturaleza_ID.Caption = ""
        LblNaturaleza_ID.ToolTipText = ""
    End If
End Sub








