VERSION 5.00
Begin VB.Form FrmProceso 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Proceso Electoral"
   ClientHeight    =   1710
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   9795
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1710
   ScaleWidth      =   9795
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdAceptar 
      Appearance      =   0  'Flat
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   8460
      Picture         =   "FrmProceso.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Aceptar"
      Top             =   900
      Width           =   600
   End
   Begin VB.CommandButton CmdSale 
      Appearance      =   0  'Flat
      Caption         =   "&Sale"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   9120
      Picture         =   "FrmProceso.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Salir del Formulario"
      Top             =   900
      Width           =   600
   End
   Begin VB.ComboBox CboProceso 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      ItemData        =   "FrmProceso.frx":1994
      Left            =   60
      List            =   "FrmProceso.frx":1996
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Tag             =   "Dato"
      Top             =   420
      Width           =   9675
   End
   Begin VB.Label LblEtiqueta 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Por Favor Ingrese Proceso Electoral"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   60
      TabIndex        =   1
      Tag             =   "No"
      Top             =   120
      Width           =   4410
   End
End
Attribute VB_Name = "FrmProceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdAceptar_Click()

  If CboProceso.ListCount = 0 Then Exit Sub
  Glo.idproceso = CboProceso.ItemData(CboProceso.ListIndex)
  Glo.TIPOPROCESO = CboProceso.List(CboProceso.ListIndex)
  
  Call BasInicio.PProceso 'Verificar para que sirve
  
  Unload Me
  Set FrmProceso = Nothing
  
End Sub

Private Sub CmdSale_Click()
  End
End Sub

Private Sub Form_Load()

    Dim objConexion As ClsConexion, Rs As ADODB.Recordset, strSql As String
    Set objConexion = New ClsConexion
    
   ' strSql = "Select codigo, " & _
    "Proceso.nombre + ' ' + Eleccion.nombre + ' DEL ' + " & _
    "Convert(varchar, Eleccion.fecha,'dd/Month/yy') As nombre " & _
    "From Eleccion Left Join Proceso ON Eleccion.idProceso = Eleccion.codigo "
    
        
    strSql = "Select codigo, nombre From TipoProceso"
    
    Set Rs = objConexion.Consulta(strSql)
    CboProceso.Clear
    If Rs.RecordCount > 0 Then Rs.MoveFirst
    For i = 0 To Rs.RecordCount - 1
        CboProceso.AddItem "" & Rs!Nombre
        CboProceso.ItemData(CboProceso.NewIndex) = "" & Rs!Codigo
        Rs.MoveNext
    Next i
    Rs.Close
    If CboProceso.ListCount = 0 Then
       CboProceso.Enabled = False
     Else
       CboProceso.ListIndex = 0
    End If
  Set objConexion = Nothing
  Set Rs = Nothing
  
End Sub


