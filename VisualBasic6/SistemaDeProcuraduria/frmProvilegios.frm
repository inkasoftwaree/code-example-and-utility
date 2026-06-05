VERSION 5.00
Begin VB.Form frmPrivilegios 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Permisos"
   ClientHeight    =   7695
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6165
   Icon            =   "frmProvilegios.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7695
   ScaleWidth      =   6165
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   5295
      Picture         =   "frmProvilegios.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Salir"
      Top             =   6660
      Width           =   800
   End
   Begin VB.CommandButton CmdGrabar 
      Appearance      =   0  'Flat
      Caption         =   "&Grabar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   4455
      Picture         =   "frmProvilegios.frx":2594
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Grabar"
      Top             =   6660
      Width           =   800
   End
   Begin VB.ListBox lstPermisos 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6540
      Left            =   0
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   0
      Width           =   6075
   End
   Begin VB.Label lblIDUsuario 
      BackColor       =   &H00FFC0FF&
      Height          =   330
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Visible         =   0   'False
      Width           =   870
   End
End
Attribute VB_Name = "frmPrivilegios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private strSQL As String
Private ObjFunciones As ClsFunciones
Private Sub CmdGrabar_Click()

    Dim objConexion As ClsConexion, intResultado As Integer
    Set objConexion = New ClsConexion
    strSQL = "Update Configuracion SET pactualiza = '?', " & _
    "preporte = '?', ptribunalconstitucional = '?' Where idpersonal = ?"
    intResultado = objConexion.Actualizacion(ObjFunciones.Prm(strSQL, _
    IIf(lstPermisos.Selected(0) = True, "1", "0"), _
    IIf(lstPermisos.Selected(1) = True, "1", "0"), _
    IIf(lstPermisos.Selected(2) = True, "1", "0"), _
    Val(lblIDUsuario.Caption)))
    
    Dim ObjSeguridad As clsSeguridad
    Set ObjSeguridad = New clsSeguridad
    ObjSeguridad.RefrescaRatios TUsuario.Codigo
    Set ObjSeguridad = Nothing
    Unload Me
End Sub
Private Sub CmdSalir_Click()
    Unload Me
    Set FrmConfiguracion = Nothing
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub
Private Sub Form_Load()
    Set ObjFunciones = New ClsFunciones
    ObjFunciones.QuitarMenuFormulario (Me.hwnd)
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Set ObjFunciones = Nothing
End Sub
Public Sub PermisosDe(intIDUsuario As Integer)

    lblIDUsuario.Caption = intIDUsuario
    
    lstPermisos.AddItem "Actualizar Expedientes"
    lstPermisos.AddItem "Reportes"
    lstPermisos.AddItem "Expedientes Tribunal Constitucional"
    
    Dim Rs As ADODB.Recordset, objConexion As ClsConexion, intResultado As Integer
    Set objConexion = New ClsConexion
    strSQL = "SELECT pactualiza, preporte, ptribunalconstitucional FROM Configuracion WHERE idpersonal = " & intIDUsuario
    Set Rs = objConexion.Consulta(strSQL)
    
    If Rs.RecordCount <> 0 Then
        If Rs!PActualiza = "1" Then lstPermisos.Selected(0) = True
        If Rs!preporte = "1" Then lstPermisos.Selected(1) = True
        If Rs!ptribunalconstitucional = "1" Then lstPermisos.Selected(2) = True
    Else
        strSQL = "Insert Into Configuracion (codigo,idpersonal) Values (S_CONFIGURACION.NEXTVAL," & intIDUsuario & ")"
        intResultado = objConexion.Actualizacion(strSQL)
    End If
    
    Set objConexion = Nothing
    Set Rs = Nothing
End Sub




