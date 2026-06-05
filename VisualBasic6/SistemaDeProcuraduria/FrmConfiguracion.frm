VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmConfiguracion 
   BackColor       =   &H8000000B&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configuración"
   ClientHeight    =   8010
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   6435
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmConfiguracion.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8010
   ScaleWidth      =   6435
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab sst 
      Height          =   6855
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   6285
      _ExtentX        =   11086
      _ExtentY        =   12091
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Configuración"
      TabPicture(0)   =   "FrmConfiguracion.frx":08CA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label4"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "tre"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Otros"
      TabPicture(1)   =   "FrmConfiguracion.frx":08E6
      Tab(1).ControlEnabled=   0   'False
      Tab(1).ControlCount=   0
      Begin MSComctlLib.TreeView tre 
         Height          =   5955
         Left            =   135
         TabIndex        =   4
         Top             =   765
         Width           =   5910
         _ExtentX        =   10425
         _ExtentY        =   10504
         _Version        =   393217
         Indentation     =   441
         LineStyle       =   1
         Style           =   7
         Checkboxes      =   -1  'True
         BorderStyle     =   1
         Appearance      =   1
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Campos que se muestran en Excel"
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
         Left            =   120
         TabIndex        =   3
         Tag             =   "No"
         Top             =   420
         Width           =   3450
      End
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
      Left            =   4680
      Picture         =   "FrmConfiguracion.frx":0902
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Grabar"
      Top             =   6930
      Width           =   800
   End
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
      Left            =   5520
      Picture         =   "FrmConfiguracion.frx":25CC
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir"
      Top             =   6960
      Width           =   800
   End
End
Attribute VB_Name = "FrmConfiguracion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private strSQL As String
Private ObjFunciones As ClsFunciones
Private Sub CmdGrabar_Click()
    Dim objConexion As ClsConexion, intResultado As Integer, strCampos As String, I As Integer
    Set objConexion = New ClsConexion
    strCampos = ""
    For I = 1 To tre.Nodes.Count
        If Mid(tre.Nodes(I).Key, 2) <> "consulta" Then
            If tre.Nodes(I).Checked = True Then
                strCampos = strCampos & tre.Nodes(I).Key & "/"
            End If
        End If
    Next I
    strSQL = "UPDATE CONFIGURACION SET CONSULTAEXCELEXPEDIENTE = '?' " & _
    "WHERE IDPERSONAL = ?"
    intResultado = objConexion.Actualizacion(ObjFunciones.Prm(strSQL, _
    strCampos, TUsuario.Codigo))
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
    Ratios
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Set ObjFunciones = Nothing
End Sub
Private Sub Ratios()
    Dim Nd As Node, ND2 As Node
    tre.ImageList = FrmDibujos.Image16
    tre.CheckBoxes = True
    tre.Nodes.Clear
    
    Set Nd = tre.Nodes.Add(, , "1consulta", "Consulta Expediente", "consulta")
    Nd.Tag = "Padre"
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1fechaingreso", "FECHA INGRESO", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1legajo", "LEGAJO", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1expediente", "EXPEDIENTE", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1materia", "MATERIA", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1demandante", "DEMANDANTE", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1demandado", "DEMANDADO", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1partecivil", "PARTE CIVIL", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1naturaleza", "NATURALEZA", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1proceso", "PROCESO", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1fiscalia", "FISCALIA", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1juzgado", "JUZGADO", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1region", "REGION", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1provincia", "PROVINCIA", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1distrito", "DISTRITO", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1detalle", "DETALLE", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1estado", "ESTADO", "campo")
    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "1sala", "SALA", "campo")
    
'    Set Nd = tre.Nodes.Add(, , "2consulta", "Consulta Expediente", "consulta")
'    Nd.Tag = "Padre"
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2fechaingreso", "FECHA INGRESO", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2legajo", "LEGAJO", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2expediente", "EXPEDIENTE", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2materia", "MATERIA", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2demandante", "DEMANDANTE", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2demandado", "DEMANDADO", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2partecivil", "PARTE CIVIL", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2naturaleza", "NATURALEZA", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2proceso", "PROCESO", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2fiscalia", "FISCALIA", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2juzgado", "JUZGADO", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2region", "REGION", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2provincia", "PROVINCIA", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2distrito", "DISTRITO", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2detalle", "DETALLE", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2estado", "ESTADO", "campo")
'    Set ND2 = tre.Nodes.Add(Nd.Index, tvwChild, "2sala", "SALA", "campo")
    
    Dim Rs As ADODB.Recordset, objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta("SELECT * FROM Configuracion WHERE idpersonal = " & TUsuario.Codigo)
    If Rs.RecordCount <> 0 Then
        If Trim(Rs!CONSULTAEXCELEXPEDIENTE) <> "" Then
            Dim arrCampos, strSelect As String, I As Integer
            arrCampos = Split("" & Rs!CONSULTAEXCELEXPEDIENTE, "/")
            For I = LBound(arrCampos) To UBound(arrCampos)
                If Trim(arrCampos(I)) <> "" Then
                    tre.Nodes(LCase(Trim(arrCampos(I)))).Checked = True
                End If
            Next I
        End If
    Else
        Dim intResultado As Integer
        intResultado = objConexion.Actualizacion("INSERT INTO Configuracion (codigo,idpersonal) VALUES (S_CONFIGURACION.NEXTVAL," & TUsuario.Codigo & ")")
    End If
    
    Set objConexion = Nothing
    Set Rs = Nothing
End Sub

Private Sub tre_NodeCheck(ByVal Node As MSComctlLib.Node)
    If Mid(Node.Key, 2) = "consulta" Then
        Dim N As Integer
        If Node.Children > 0 Then
            N = Node.Child.Index
            If Node.Checked = True Then
                tre.Nodes(N).Checked = True
            ElseIf Node.Checked = False Then
                tre.Nodes(N).Checked = False
            End If
            While N <> Node.Child.LastSibling.Index
                N = tre.Nodes(N).Next.Index
                If Node.Checked = True Then
                    tre.Nodes(N).Checked = True
                ElseIf Node.Checked = False Then
                    tre.Nodes(N).Checked = False
                End If
            Wend
        End If
    End If
End Sub
