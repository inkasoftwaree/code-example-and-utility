VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmEleccion 
   BackColor       =   &H80000004&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7485
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10230
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmTipoProceso.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7485
   ScaleWidth      =   10230
   StartUpPosition =   2  'CenterScreen
   Begin SofJeov.cCbo cboTipo 
      Height          =   375
      Left            =   105
      TabIndex        =   16
      Top             =   315
      Width           =   5415
      _extentx        =   9551
      _extenty        =   661
   End
   Begin VB.Frame FraBotones 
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
      TabIndex        =   6
      Top             =   6300
      Width           =   10080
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
         Style           =   1  'Graphical
         TabIndex        =   11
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
         Style           =   1  'Graphical
         TabIndex        =   10
         Tag             =   "Edita"
         ToolTipText     =   "Editar"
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
         Style           =   1  'Graphical
         TabIndex        =   9
         Tag             =   "Edita"
         ToolTipText     =   "Cancelar"
         Top             =   75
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
         Style           =   1  'Graphical
         TabIndex        =   8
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
         Left            =   2540
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar"
         Top             =   60
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   330
         Left            =   4860
         TabIndex        =   12
         Top             =   300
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
      End
   End
   Begin VB.TextBox TxtRENIEC 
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
      Height          =   360
      Left            =   1800
      MaxLength       =   150
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   1020
      Width           =   8355
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   4800
      Left            =   60
      TabIndex        =   3
      Top             =   1440
      Width           =   10110
      _ExtentX        =   17833
      _ExtentY        =   8467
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
   Begin VB.TextBox TxtNombre 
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
      Height          =   600
      Left            =   5700
      MaxLength       =   150
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   60
      Width           =   4455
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
      Left            =   1560
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   7200
      Visible         =   0   'False
      Width           =   870
   End
   Begin MSComCtl2.DTPicker TxtFecha 
      Height          =   360
      Left            =   60
      TabIndex        =   14
      Top             =   1020
      Width           =   1665
      _ExtentX        =   2937
      _ExtentY        =   635
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   16777215
      CalendarForeColor=   0
      CalendarTrailingForeColor=   16711680
      CustomFormat    =   "dddd dd MMMM 'de' yyyy"
      Format          =   20578305
      CurrentDate     =   37180
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha ejecución"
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
      Height          =   255
      Left            =   60
      TabIndex        =   15
      Tag             =   "No"
      Top             =   720
      Width           =   1605
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de Proceso"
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
      Height          =   255
      Left            =   60
      TabIndex        =   13
      Tag             =   "No"
      Top             =   60
      Width           =   1605
   End
   Begin VB.Label LblReniec 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre alternativo (SINONIMO-RENIEC)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   1860
      TabIndex        =   5
      Top             =   720
      Visible         =   0   'False
      Width           =   4005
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
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   4800
      TabIndex        =   0
      Top             =   60
      Width           =   855
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "frmEleccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private objFunciones As ClsFunciones
Private Rs As ADODB.Recordset
Private varSql As String
Private GRABAR As Integer
Private Codigo As Integer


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
  
  varSql = "SELECT Eleccion.codigo, Eleccion.idproceso, Proceso.nombre As proceso, " & _
  "Eleccion.nombre nombre, Eleccion.nombrealternativo As nombrealternativo, " & _
  "Eleccion.fecha  As fecha " & _
  "FROM Eleccion Left Join Proceso ON Eleccion.idproceso = Proceso.codigo " & _
  "Where Eleccion.codigo <> 0 ? ORDER BY Eleccion.nombre"

  Set Rs = objConexion.Consulta(objFunciones.Parametros(varSql, sCriterio))
  Set DataGrid1.DataSource = Rs
  
  DataGrid1.Columns(0).Width = 0
  DataGrid1.Columns(1).Width = 0
  
  DataGrid1.Columns(2).Caption = "Tipo Proceso"
  DataGrid1.Columns(2).Width = 4500
  DataGrid1.Columns(3).Caption = "Proceso"
  DataGrid1.Columns(3).Width = 3400
  
  DataGrid1.Columns(4).Caption = "Nombre alternativo"
  DataGrid1.Columns(4).Width = 0
  
  DataGrid1.Columns(5).Caption = "Fecha"
  DataGrid1.Columns(5).Width = 1700

  
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEdita.Enabled = Estado: CmdElimina.Enabled = Estado
  'CmdBusca.Enabled = Estado

  BarraCursor.Enabled = Estado
  
'  If GRABAR = 2 Then
'     CmdBusca.Enabled = False
'   Else
'     CmdBusca.Enabled = True
'  End If
  
End Sub







Private Sub CmdEdita_Click()
  GRABAR = 2
  Call MoverCursor
  DataGrid1.Enabled = False
  TxtCodigo.Locked = True
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  CmdEdita.Enabled = False
  cboTipo.Enabled = False
  TxtNombre.SetFocus
  
End Sub

Private Sub CmdElimina_Click()

  If Rs.State = adStateClosed Then Exit Sub
  If Rs.RecordCount = 0 Then Exit Sub
  If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
      
     
     'Pregunta al eliminar
     varSql = "SELECT ideleccion FROM Lista WHERE ideleccion = " & Rs!Codigo
     
     Dim Rc As ADODB.Recordset, objConexion As ClsConexion
     Set Rc = New ADODB.Recordset
     Set objConexion = New ClsConexion
     
     Set Rc = objConexion.Consulta(varSql)
     If Rc.RecordCount > 0 Then
        MsgBox ("No se puede eliminar el registro porque esta asociado a otro registro")
        Exit Sub
     End If
     
     varSql = "DELETE FROM Eleccion WHERE codigo = " & Rs!Codigo
     objConexion.Actualizacion (varSql)
                    
     Call Actualizar
     Call BotonesMantenimiento(True)
     Call BotonesGrabar(False)

     If Rs.RecordCount <= 0 Then
        Call BotonesMantenimiento(False)
     End If
     TConsulta.Actualizo = True
  End If
  
End Sub

Private Sub CmdGraba_Click()

  If Trim(TxtNombre.Text) = "" Or Trim(TxtRENIEC.Text) = "" Then
     MsgBox ("Por favor Ingrese Nombre o nombre alternativo")
     TxtNombre.SetFocus
     Exit Sub
  End If
  If cboTipo.Codigo = 0 Then
     MsgBox ("Por favor Ingrese Tipo Proceso")
     Exit Sub
  End If
  
  Dim objConexion As ClsConexion, varResultado As Integer
  Set objConexion = New ClsConexion
  
  If GRABAR = 1 Then
     varSql = "INSERT INTO Eleccion (idproceso, nombre, fecha, nombrealternativo) " & _
     "VALUES (?,'?','?','?')"
     varResultado = objConexion.Actualizacion( _
                 objFunciones.Parametros( _
                 varSql, cboTipo.Codigo, UCase(Trim(TxtNombre.Text)), _
                 TxtFecha.Value, Trim(TxtRENIEC.Text)))
    ElseIf GRABAR = 2 Then
     varSql = "UPDATE Eleccion SET nombre = '?', fecha = '?', nombrealternativo = '?' " & _
     " WHERE codigo = ?"
     varResultado = objConexion.Actualizacion( _
                 objFunciones.Parametros( _
                 varSql, UCase(Trim(TxtNombre.Text)), _
                 Format(TxtFecha.Value, "dd/mm/yyyy"), Trim(TxtRENIEC.Text), Val(TxtCodigo.Text)))
  End If
  
  Call Actualizar

  DataGrid1.Enabled = True
  cboTipo.Enabled = True
 
  objFunciones.ActualizaObjeto Me, True, True

  TxtNombre.SetFocus
 
  GRABAR = 1
 
  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)
  TConsulta.Actualizo = True

 
End Sub

Private Sub CmdCancela_Click()
    GRABAR = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    objFunciones.ActualizaObjeto Me, True, True
    DataGrid1.Enabled = True
    If Rs.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
    TxtNombre.SetFocus
    cboTipo.Enabled = True

End Sub
Private Sub CmdSale_Click()
    'objFunciones.ShowForm True, Me
    
    Unload Me
    Set frmEleccion = Nothing
    
End Sub
Private Sub PosicionarControles()
  'DataGrid1.Height = Me.Height - 600
  'FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 100
  
 ' FraBuscar.Move FraBotones.Left, FraBotones.Top
 

      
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
 
 cboTipo.EjecutaConsulta comboProceso
  
 Call BotonesMantenimiento(True)
 Call BotonesGrabar(False)
   
 Call Actualizar
 
 objFunciones.ActualizaObjeto Me, True, True
 objFunciones.QuitarMenuFormulario (Me.hwnd)
 GRABAR = 1
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    CmdCancela.Enabled = Estado
End Sub
Private Sub MoverCursor()

  If Rs.State = adStateClosed Then Exit Sub
  If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
  
  TxtCodigo.Text = "" & Rs!Codigo
  
  cboTipo.Codigo = 0 & Rs!idproceso
  cboTipo.Nombre = "" & Rs!PROCESO
  
  TxtNombre.Text = "" & Rs!Nombre
  
  TxtRENIEC.Text = "" & Rs!NombreAlternativo
  
  If Not IsNull(Rs!FECHA) Then
     TxtFecha.Value = Rs!FECHA
  End If

End Sub





Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

 If GRABAR = 2 Then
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

Private Sub Form_Resize()
  Call PosicionarControles
End Sub




