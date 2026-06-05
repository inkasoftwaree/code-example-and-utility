VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmVinculo 
   BackColor       =   &H00000000&
   Caption         =   "Vincular Escrito"
   ClientHeight    =   6270
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11055
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   6270
   ScaleWidth      =   11055
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdReporte 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      Caption         =   "&Reporte"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   10200
      Picture         =   "Form1.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Ver reporte del Expediente"
      Top             =   2250
      Width           =   750
   End
   Begin VB.TextBox TxtExpediente 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   435
      Left            =   75
      MaxLength       =   4
      TabIndex        =   19
      Tag             =   "Daton"
      Top             =   1710
      Width           =   1050
   End
   Begin VB.TextBox TxtEscritoNumero 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   9945
      MaxLength       =   3
      TabIndex        =   4
      Tag             =   "Dato"
      ToolTipText     =   "Aqui va el numero del escrito"
      Top             =   1800
      Width           =   585
   End
   Begin VB.TextBox TxtEscritoLetra 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   10575
      MaxLength       =   3
      TabIndex        =   3
      Tag             =   "Dato"
      ToolTipText     =   "Aqui va la letra del escrito"
      Top             =   1800
      Width           =   435
   End
   Begin VB.CommandButton cmdVincula 
      Appearance      =   0  'Flat
      Caption         =   "&Vincular"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   10215
      Picture         =   "Form1.frx":1CCA
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "Graba"
      ToolTipText     =   "Grabar"
      Top             =   4290
      Width           =   750
   End
   Begin VB.CommandButton cmdCancela 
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
      Height          =   900
      Left            =   10200
      Picture         =   "Form1.frx":3994
      Style           =   1  'Graphical
      TabIndex        =   1
      Tag             =   "Edita"
      ToolTipText     =   "Cancelar"
      Top             =   5250
      Width           =   750
   End
   Begin MSComctlLib.TreeView trvResultado 
      Height          =   3885
      Left            =   75
      TabIndex        =   0
      Tag             =   "Nuevo"
      Top             =   2250
      Width           =   10020
      _ExtentX        =   17674
      _ExtentY        =   6853
      _Version        =   393217
      Indentation     =   529
      LineStyle       =   1
      Style           =   7
      FullRowSelect   =   -1  'True
      HotTracking     =   -1  'True
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Documento.cCbo cboTipoExpediente 
      Height          =   390
      Left            =   75
      TabIndex        =   18
      Tag             =   "Daton"
      Top             =   1305
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   688
      TamañoFuente    =   9.75
   End
   Begin MSComCtl2.DTPicker TxtAño 
      Height          =   435
      Left            =   1170
      TabIndex        =   20
      Tag             =   "Daton"
      Top             =   1710
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   767
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   0
      CalendarForeColor=   8453888
      CalendarTrailingForeColor=   16711680
      CustomFormat    =   "yyyy"
      Format          =   59113475
      UpDown          =   -1  'True
      CurrentDate     =   37180
      MinDate         =   -108750
   End
   Begin VB.Label lblCodigoDocumento 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4275
      TabIndex        =   32
      Tag             =   "Dato"
      Top             =   1050
      Visible         =   0   'False
      Width           =   135
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PROVINCIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   6075
      TabIndex        =   31
      Tag             =   "No"
      Top             =   1530
      Width           =   1080
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "MATERIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   2295
      TabIndex        =   30
      Top             =   1530
      Width           =   885
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DISTRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   7875
      TabIndex        =   29
      Tag             =   "No"
      Top             =   1575
      Width           =   960
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "REGIÓN"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   4320
      TabIndex        =   28
      Tag             =   "No"
      Top             =   1530
      Width           =   735
   End
   Begin VB.Label lblRegion 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Index           =   1
      Left            =   4320
      TabIndex        =   27
      Tag             =   "No"
      Top             =   1800
      Width           =   1710
   End
   Begin VB.Label lblProvincia 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Index           =   1
      Left            =   6075
      TabIndex        =   26
      Tag             =   "No"
      Top             =   1800
      Width           =   1755
   End
   Begin VB.Label lblDistrito 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Index           =   1
      Left            =   7875
      TabIndex        =   25
      Tag             =   "No"
      Top             =   1800
      Width           =   2025
   End
   Begin VB.Label lblMateria 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Index           =   1
      Left            =   2295
      TabIndex        =   24
      Tag             =   "No"
      Top             =   1800
      Width           =   1980
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ESCRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   9945
      TabIndex        =   23
      Tag             =   "No"
      Top             =   180
      Width           =   870
   End
   Begin VB.Label lblEscritoLetra 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   10530
      TabIndex        =   22
      Tag             =   "No"
      Top             =   450
      Width           =   450
   End
   Begin VB.Label lblEscritoNumero 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   9945
      TabIndex        =   21
      Tag             =   "No"
      Top             =   450
      Width           =   540
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "AL EXPEDIENTE"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   75
      TabIndex        =   17
      Tag             =   "No"
      Top             =   990
      Width           =   2145
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DEL EXPEDIENTE"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   75
      TabIndex        =   16
      Tag             =   "No"
      Top             =   0
      Width           =   2205
   End
   Begin VB.Label lblMateria 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Index           =   0
      Left            =   2295
      TabIndex        =   15
      Tag             =   "No"
      Top             =   450
      Width           =   1980
   End
   Begin VB.Label lblDistrito 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Index           =   0
      Left            =   7875
      TabIndex        =   14
      Tag             =   "No"
      Top             =   450
      Width           =   2025
   End
   Begin VB.Label lblProvincia 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Index           =   0
      Left            =   6075
      TabIndex        =   13
      Tag             =   "No"
      Top             =   450
      Width           =   1755
   End
   Begin VB.Label lblRegion 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Index           =   0
      Left            =   4320
      TabIndex        =   12
      Tag             =   "No"
      Top             =   450
      Width           =   1710
   End
   Begin VB.Label lblCodigoExpediente 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3975
      TabIndex        =   11
      Tag             =   "Dato"
      Top             =   1050
      Visible         =   0   'False
      Width           =   135
   End
   Begin VB.Label LblEscrito 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   " ESCRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   9900
      TabIndex        =   10
      Tag             =   "No"
      Top             =   1485
      Width           =   945
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "REGIÓN"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   4320
      TabIndex        =   9
      Tag             =   "No"
      Top             =   225
      Width           =   735
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DISTRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   7875
      TabIndex        =   8
      Tag             =   "No"
      Top             =   180
      Width           =   960
   End
   Begin VB.Label lblExpediente 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "J-0258-2005"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   435
      Index           =   0
      Left            =   75
      TabIndex        =   7
      Tag             =   "No"
      Top             =   375
      Width           =   2145
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "MATERIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   2295
      TabIndex        =   6
      Top             =   180
      Width           =   885
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PROVINCIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   6075
      TabIndex        =   5
      Tag             =   "No"
      Top             =   180
      Width           =   1080
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000005&
      FillColor       =   &H00404040&
      Height          =   1110
      Left            =   -75
      Top             =   -150
      Width           =   12000
   End
End
Attribute VB_Name = "frmVinculo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private objFunciones As ClsFunciones


Dim strSql As String
Private bolTermino As Boolean
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
(ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

Const LVM_FIRST = &H1000&
Const LVM_HITTEST = LVM_FIRST + 18


Const TV_FIRST As Long = &H1100
Const TVM_GETNEXTITEM As Long = (TV_FIRST + 10)
Const TVM_DELETEITEM As Long = (TV_FIRST + 1)
Const TVGN_ROOT As Long = &H0
Const WM_SETREDRAW As Long = &HB


Private Const LB_SETTABSTOPS = &H192


'Code by Lúcio Chaves (luciochaves@bol.com.br)
'This program needs a textbox ('Text1') on a form
Private Const SHACF_AUTOAPPEND_FORCE_OFF = &H80000000
Private Const SHACF_AUTOAPPEND_FORCE_ON = &H40000000
Private Const SHACF_AUTOSUGGEST_FORCE_OFF = &H20000000
Private Const SHACF_AUTOSUGGEST_FORCE_ON = &H10000000
Private Const SHACF_DEFAULT = &H0
Private Const SHACF_FILESYSTEM = &H1
Private Const SHACF_URLHISTORY = &H2
Private Const SHACF_URLMRU = &H4
Private Const SHACF_USETAB = &H8
Private Const SHACF_URLALL = (SHACF_URLHISTORY Or SHACF_URLMRU)
Private Declare Sub SHAutoComplete Lib "shlwapi.dll" (ByVal hwndEdit As Long, ByVal dwFlags As Long)
'FIN DE AUTOCOMPLETAR

Private Sub CmdCancela_Click()
    Unload Me
    Set frmVinculo = Nothing
End Sub


Private Sub cmdReporte_Click()
    
    If Val(lblCodigoExpediente.Caption) = 0 Then Exit Sub
    Dim strCriterioExpediente As String, strCriterioEscrito As String
    
    strCriterioExpediente = " And Expediente.codigo = " & Val(lblCodigoExpediente.Caption)
    strCriterioEscrito = " And Documento.idexpediente = " & Val(lblCodigoExpediente.Caption)
    
    Dim objRpt As clsReporte
    Set objRpt = New clsReporte
    objRpt.Expediente strCriterioExpediente, strCriterioEscrito
    Set objRpt = Nothing
End Sub

Private Sub cmdVincula_Click()
    If Val(lblCodigoExpediente.Caption) = 0 Then
        MsgBox ("Falta ingresar expediente")
        Exit Sub
    End If
    
    Dim objVinculo As clsVinculo, bolResultado As Boolean
    Set objVinculo = New clsVinculo
    bolResultado = objVinculo.VinculaDocumento(Val(lblCodigoDocumento.Caption), _
    Val(lblCodigoExpediente.Caption), _
    Val(TxtEscritoNumero.Text), _
    Trim$(TxtEscritoLetra.Text))
    Set objVinculo = Nothing
    If bolResultado = True Then
        MsgBox ("El Escrito fue vinculado con exito")
        Unload Me
        Set frmVinculo = Nothing
    End If
    
    
End Sub

Private Sub Form_Activate()
    bolTermino = True
    TxtExpediente.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    Set objFunciones = New ClsFunciones
    objFunciones.QuitarMenuFormulario Me.hwnd
    cmdVincula.Picture = FrmDibujos.Image48.ListImages("vincula").Picture
    cboTipoExpediente.EjecutaConsulta (comboTipoExpediente)
    cboTipoExpediente.Codigo = TDefecto.CodigoTipoExpediente
    TxtAño.Value = Date
    
End Sub



Public Sub MoverCursor(intCodigo As Integer)
    
    Dim objVinculo As clsVinculo, Rs As ADODB.Recordset
    Set objVinculo = New clsVinculo
    Set Rs = New ADODB.Recordset
    
    Set Rs = objVinculo.BuscaDocumento(intCodigo)
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    
    lblCodigoDocumento.Caption = "" & Rs!idescrito
    lblExpediente(0).Caption = "" & Rs!Expediente
    lblMateria(0).Caption = "" & Rs!materia
    
    lblRegion(0).Caption = "" & Rs!Region
    lblProvincia(0).Caption = "" & Rs!Provincia
    lblDistrito(0).Caption = "" & Rs!Distrito
    
    lblEscritoNumero.Caption = "" & Rs!ESCRITONUMERO
    lblEscritoLetra.Caption = "" & Trim("" & Rs!ESCRITOLETRA)
    
    TxtEscritoNumero.Text = "" & Rs!ESCRITONUMERO
    TxtEscritoLetra.Text = "" & Trim("" & Rs!ESCRITOLETRA)
    
    
End Sub

Private Sub trvResultado_DblClick()
    
    If trvResultado.Nodes.Count = 0 Then Exit Sub
    Dim strCriterioExpediente As String, strCriterioEscrito As String
    
    '    If Left(Trim(trvResultado.SelectedItem.Tag), 1) = "1" Then
    '        strCriterioExpediente = " And Expediente.codigo = " & Val(Mid(Trim(trvResultado.SelectedItem.Tag), 3, 6))
    '        strCriterioEscrito = " And Documento.idexpediente = " & Val(Mid(Trim(trvResultado.SelectedItem.Tag), 3, 6))
    If Left(Trim(trvResultado.SelectedItem.Tag), 1) = "2" Then
        strCriterioExpediente = " And Expediente.codigo = " & Val(lblCodigoExpediente.Caption)
        strCriterioEscrito = " And Documento.codigo = " & Val(Mid(Trim(trvResultado.SelectedItem.Tag), 3, 6))
    End If
    
    Dim objRpt As clsReporte
    Set objRpt = New clsReporte
    objRpt.Expediente strCriterioExpediente, strCriterioEscrito
    Set objRpt = Nothing
    
End Sub

Private Sub TxtAño_Change()
    BuscaExpediente Val(cboTipoExpediente.Codigo), Val(Trim(TxtExpediente.Text)), Format(TxtAño.Value, "yyyy")
End Sub

Private Sub TxtEscritoLetra_LostFocus()
    TxtEscritoLetra.Text = UCase(TxtEscritoLetra.Text)
End Sub

Private Sub TxtEscritoNumero_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub

Private Sub TxtExpediente_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        BuscaExpediente Val(cboTipoExpediente.Codigo), Val(TxtExpediente.Text), Format(TxtAño.Value, "yyyy")
    End If
End Sub

Private Sub TxtExpediente_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii, 1, 10000)
End Sub

Private Sub BuscaExpediente(intIDTipo As Integer, intExpediente As Integer, strAno As String)
    
    Dim objDocumento As clsDocumento, Rs As ADODB.Recordset, i As Integer
    
    Set objDocumento = New clsDocumento
    
    Set Rs = objDocumento.EscritosDelVinculo(intIDTipo, intExpediente, strAno)
    
    If Rs.RecordCount <> 0 Then
        
        lblCodigoExpediente.Caption = "" & Rs!Codigo
        lblRegion(1).Caption = ""
        lblProvincia(1).Caption = ""
        lblDistrito(1).Caption = ""
        
        lblRegion(1).Caption = "" & Rs!Region
        lblProvincia(1).Caption = "" & Rs!Provincia
        lblDistrito(1).Caption = "" & Rs!Distrito
        
        lblMateria(1).Caption = "" & Rs!materia
        
        Dim ND As Node, Nd2 As Node
        Dim strTexto As String
        trvResultado.ImageList = FrmDibujos.Image16
        trvResultado.Nodes.Clear
        SendMessage trvResultado.hwnd, WM_SETREDRAW, False, 0
        Dim sN As Double: sN = 0
        Dim strExpediente As String * 11
        Dim strEscrito As String * 7
        If Rs.RecordCount <> 0 Then
            'Rs.MoveFirst
            'strExpediente = Trim$("" & Rs!Expediente) & String(11 - Len(Trim$("" & Rs!Expediente)), " ")
            'strTexto = strExpediente
            'Set ND = trvResultado.Nodes.Add(, , , strTexto, "expedientevalido")
            'strTexto = "1-" & String(6 - Len(Rs!Codigo), "0") & Rs!Codigo
            'ND.Tag = strTexto
            For i = 0 To Rs.RecordCount - 1
                strEscrito = Trim$("" & Rs!Escrito) & String(7 - Len(Trim$("" & Rs!Escrito)), " ")
                strTexto = strEscrito & Rs!Recurrente & " - " & Rs!Cargo
                Set Nd2 = trvResultado.Nodes.Add(, tvwChild, , strTexto, "escritovalido")
                strTexto = "2-" & String(6 - Len(Rs!idescrito), "0") & Rs!idescrito
                Nd2.Tag = strTexto
                Rs.MoveNext
            Next i
        End If
        SendMessage trvResultado.hwnd, WM_SETREDRAW, True, 0
        Set Rs = Nothing
        Set objDocumento = Nothing
        
    Else
        
        lblCodigoExpediente.Caption = ""
        lblRegion(1).Caption = ""
        lblProvincia(1).Caption = ""
        lblDistrito(1).Caption = ""
        lblMateria(1).Caption = ""
        trvResultado.Nodes.Clear
        
    End If
    
    
    
End Sub
