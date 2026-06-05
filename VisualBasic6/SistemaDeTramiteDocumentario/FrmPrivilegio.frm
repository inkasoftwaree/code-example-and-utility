VERSION 5.00
Begin VB.Form FrmPrivilegio 
   BackColor       =   &H00000000&
   Caption         =   "Privilegios"
   ClientHeight    =   5850
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6150
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmPrivilegio.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5850
   ScaleWidth      =   6150
   StartUpPosition =   1  'CenterOwner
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
      Left            =   4350
      Picture         =   "FrmPrivilegio.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   4
      Tag             =   "Graba"
      ToolTipText     =   "Grabar"
      Top             =   4725
      Width           =   800
   End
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
      Left            =   5250
      Picture         =   "FrmPrivilegio.frx":1CD6
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Salir"
      Top             =   4725
      Width           =   800
   End
   Begin VB.ListBox LstPrivilegio 
      BackColor       =   &H00000000&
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
      Height          =   2220
      ItemData        =   "FrmPrivilegio.frx":39A0
      Left            =   75
      List            =   "FrmPrivilegio.frx":39A2
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   2400
      Width           =   6015
   End
   Begin VB.ListBox LstMenu 
      BackColor       =   &H00000000&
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
      Height          =   2220
      ItemData        =   "FrmPrivilegio.frx":39A4
      Left            =   75
      List            =   "FrmPrivilegio.frx":39A6
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   75
      Width           =   6015
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Left            =   1425
      TabIndex        =   0
      Tag             =   "Dato"
      Top             =   5100
      Visible         =   0   'False
      Width           =   105
   End
End
Attribute VB_Name = "FrmPrivilegio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim objFunciones As ClsFunciones
Private strSql As String

Private Sub CmdGraba_Click()
        
    Dim MnuNuevoDocumento As String * 1, mnuRecepcionDocumentoDelArea As String * 1
    Dim mnuDocumentoAsignado As String * 1
    Dim mnuMantenimiento As String * 1, mnuConfiguracion As String * 1
       
    Dim pAdministrador As String * 1
    Dim pVerDetalles As String * 1
    Dim pVerAreas As String * 1
    
    If LstMenu.Selected(0) = True Then MnuNuevoDocumento = "1" Else MnuNuevoDocumento = "0"
    If LstMenu.Selected(1) = True Then mnuRecepcionDocumentoDelArea = "1" Else mnuRecepcionDocumentoDelArea = "0"
    If LstMenu.Selected(2) = True Then mnuDocumentoAsignado = "1" Else mnuDocumentoAsignado = "0"
    If LstMenu.Selected(3) = True Then mnuMantenimiento = "1" Else mnuMantenimiento = "0"
    If LstMenu.Selected(4) = True Then mnuConfiguracion = "1" Else mnuConfiguracion = "0"

    If LstPrivilegio.Selected(0) = True Then pVerDetalles = "1" Else pVerDetalles = "0"
    If LstPrivilegio.Selected(1) = True Then pVerAreas = "1" Else pVerAreas = "0"
    If LstPrivilegio.Selected(2) = True Then pAdministrador = "1" Else pAdministrador = "0"
    
    strSql = "Update Privilegio Set mnuNuevoDocumento = '?', mnuRecepcionDocumentoDelArea = '?', " & _
    "mnuDocumentoAsignado = '?', mnuMantenimiento = '?', " & _
    "mnuConfiguracion = '?', pVerAreas = '?', pVerDetalles = '?', pAdministrador = '?' " & _
    "WHERE codigo = ? "
    
    strSql = objFunciones.Parametros(strSql, MnuNuevoDocumento, mnuRecepcionDocumentoDelArea, _
    mnuDocumentoAsignado, mnuMantenimiento, mnuConfiguracion, pVerAreas, pVerDetalles, pAdministrador, _
    Val(lblCodigo.Caption))
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset, ObjSeguridad
    Set objConexion = New ClsConexion
    objConexion.Actualizacion (strSql)
    
    Set objConexion = Nothing
    Set Rs = Nothing
    
    Unload Me
    
End Sub

Private Sub CmdSale_Click()
    Unload Me
    Set FrmPrivilegio = Nothing
End Sub

Public Sub MoverCursor(intCodigo As Integer)
    
    LstMenu.AddItem "Nuevo Documento"
    LstMenu.AddItem "Recepción de Documentos"
    LstMenu.AddItem "Documentos Asignados"
    LstMenu.AddItem "Mantenimiento"
    LstMenu.AddItem "Configuración"
    
    LstPrivilegio.AddItem "Ver Detalles"
    LstPrivilegio.AddItem "Ver Todas las Areas"
    LstPrivilegio.AddItem "Administrador"
          
    strSql = "Select mnuNuevoDocumento, mnuRecepcionDocumentoDelArea, " & _
    "mnuDocumentoAsignado, MnuMantenimiento, mnuConfiguracion, " & _
    "pVerAreas, pVerDetalles, pAdministrador " & _
    "From Privilegio Where codigo = " & intCodigo
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(strSql)
    
    If Rs.RecordCount <> 0 Then
        If Rs!MnuNuevoDocumento = "1" Then LstMenu.Selected(0) = True
        If Rs!mnuRecepcionDocumentoDelArea = "1" Then LstMenu.Selected(1) = True
        If Rs!mnuDocumentoAsignado = "1" Then LstMenu.Selected(2) = True
        If Rs!mnuMantenimiento = "1" Then LstMenu.Selected(3) = True
        If Rs!mnuConfiguracion = "1" Then LstMenu.Selected(4) = True
        

        If Rs!pVerDetalles = "1" Then LstPrivilegio.Selected(0) = True
        If Rs!pVerAreas = "1" Then LstPrivilegio.Selected(1) = True
        If Rs!pAdministrador = "1" Then LstPrivilegio.Selected(2) = True
        
    End If
    Rs.Close
    
    lblCodigo.Caption = intCodigo
    
    Set objConexion = Nothing
    Set Rs = Nothing
End Sub

Private Sub Form_Load()
    Set objFunciones = New ClsFunciones
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Set objFunciones = Nothing
End Sub
