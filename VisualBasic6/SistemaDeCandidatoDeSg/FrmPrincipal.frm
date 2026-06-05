VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmPrincipal 
   Appearance      =   0  'Flat
   BackColor       =   &H0000FFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SISTEMA DE REGISTRO DE ORGANIZACIONES POLITICAS Y LISTAS DE CANDIDATOS"
   ClientHeight    =   8640
   ClientLeft      =   2895
   ClientTop       =   1815
   ClientWidth     =   9960
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00000000&
   HasDC           =   0   'False
   Icon            =   "FrmPrincipal.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8640
   ScaleWidth      =   9960
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSComctlLib.StatusBar StatusBar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   0
      Top             =   8340
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   215194
            MinWidth        =   215194
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog Cajacomun 
      Left            =   2100
      Top             =   4620
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.Toolbar Barrita 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   9
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "organizacion"
            Object.ToolTipText     =   "Organización"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "lista"
            Object.ToolTipText     =   "Lista"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "electo"
            Object.ToolTipText     =   "Candidatos Electos"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "reporteorganizacion"
            Object.ToolTipText     =   "Reporte de Organizaciones Politicas"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "reportelista"
            Object.ToolTipText     =   "Reporte de Lista de Candidatos"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "reporteelecto"
            Object.ToolTipText     =   "Reporte de Candidatos Electos"
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList Imagen48 
      Left            =   2100
      Top             =   2160
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   48
      ImageHeight     =   48
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":0CCA
            Key             =   "imprimir"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":29A4
            Key             =   "reporteelecto"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":467E
            Key             =   "reporteorganizacion"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":6358
            Key             =   "reportelista"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":8032
            Key             =   "sale"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":9D0C
            Key             =   "organizacion"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":B9E6
            Key             =   "lista"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":D6C0
            Key             =   "electo"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":F39A
            Key             =   "persona"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":11074
            Key             =   "no"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":12D4E
            Key             =   "si"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList Image16 
      Left            =   1500
      Top             =   2160
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":14A28
            Key             =   "archivo"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":14DC2
            Key             =   "carpetacerrada"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmPrincipal.frx":1515C
            Key             =   "carpetaabierta"
         EndProperty
      EndProperty
   End
   Begin VB.Label LblProceso 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2835
      Left            =   0
      TabIndex        =   2
      Top             =   1080
      Visible         =   0   'False
      Width           =   11835
      WordWrap        =   -1  'True
   End
   Begin VB.Image ImgLogo 
      Height          =   2970
      Left            =   4200
      Picture         =   "FrmPrincipal.frx":154F6
      Top             =   2925
      Width           =   2400
   End
   Begin VB.Menu MnuSistema 
      Caption         =   "Configurar"
      Begin VB.Menu MnuEntidad 
         Caption         =   "Configuración"
         Shortcut        =   ^A
      End
      Begin VB.Menu MnuUsuario 
         Caption         =   "Usuario"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuRaya1 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuImpresora 
         Caption         =   "Configura Impresora"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuRaya2 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuContraseña 
         Caption         =   "Contraseña"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuRaya3 
         Caption         =   "-"
      End
      Begin VB.Menu MnuBarra 
         Caption         =   "Ver Barra de Herramienta"
         Checked         =   -1  'True
      End
      Begin VB.Menu MnuBarraEstado 
         Caption         =   "Ver Barra de Estado"
         Checked         =   -1  'True
      End
      Begin VB.Menu MnuRaya60 
         Caption         =   "-"
      End
      Begin VB.Menu MnuSalir 
         Caption         =   "Salir"
         Shortcut        =   ^Q
      End
   End
   Begin VB.Menu MnuMantenimiento 
      Caption         =   "&Mantenimiento"
      Begin VB.Menu MnuOrganizacion 
         Caption         =   "Organizaciones Politicas"
         Enabled         =   0   'False
         Shortcut        =   ^O
      End
      Begin VB.Menu MnuLista 
         Caption         =   "Listas de Candidatos"
         Enabled         =   0   'False
         Shortcut        =   ^L
      End
      Begin VB.Menu MnuRaya14 
         Caption         =   "-"
      End
      Begin VB.Menu MnuJurados 
         Caption         =   "Jurados"
         Enabled         =   0   'False
         Shortcut        =   ^J
      End
      Begin VB.Menu MnuRaya21 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuRegion 
         Caption         =   "Region"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuProvincia 
         Caption         =   "Provincia"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuDistrito 
         Caption         =   "Distrito"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuElecciones 
         Caption         =   "Elecciones"
      End
      Begin VB.Menu MnuClase 
         Caption         =   "Tipos"
         Begin VB.Menu MnuEstadoCandidato 
            Caption         =   "&Estado de Candidato"
         End
         Begin VB.Menu MnuEstadoCandidatoElecto 
            Caption         =   "&Estado de Candidato Electo"
         End
         Begin VB.Menu MnuTipoCandidato 
            Caption         =   "Tipo de Candidato"
         End
         Begin VB.Menu MnuTipoPersonero 
            Caption         =   "Tipo de Personero"
         End
         Begin VB.Menu MnuTipoIntegranteJurado 
            Caption         =   "Tipo de Integrante del Jurado"
         End
         Begin VB.Menu MnuTipoProceso 
            Caption         =   "Tipo de Proceso"
         End
      End
   End
   Begin VB.Menu MnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu MnuConsultaJEE 
         Caption         =   "Jurado Electoral Especial"
         Shortcut        =   ^{F2}
      End
      Begin VB.Menu MnuOrganizacionPolitica 
         Caption         =   "Organizaciones Politicas"
         Shortcut        =   ^{F3}
      End
      Begin VB.Menu MnuListas 
         Caption         =   "Listas de Candidatos"
         Shortcut        =   ^{F4}
      End
      Begin VB.Menu MnuElectos 
         Caption         =   "Candidatos Electos"
         Shortcut        =   ^{F5}
      End
      Begin VB.Menu MnuConsultaCandidato 
         Caption         =   "Buscar Candidato"
      End
   End
   Begin VB.Menu MnuAcercade 
      Caption         =   "&?"
   End
End
Attribute VB_Name = "FrmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'API para obtener el usuario actual
Private Sub Barrita_ButtonClick(ByVal Button As MSComctlLib.Button)
   Select Case Button.Key
        Case "organizacion": FrmOrganizacion.Show vbModal
        Case "lista": FrmLista.Show vbModal
        Case "electo": FrmElectos.Show vbModal
        Case "sale":
              Call BorrarTemp
              Call Cerrar
              Call Destruir
              End
    End Select
End Sub
Private Sub Barrita_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  StatusBar.Panels(1).Text = "Barra de herramientas"
End Sub
Private Sub Form_Load()

    Call BasInicio.Conectar
    Barrita.ImageList = Imagen48
    Barrita.Buttons("organizacion").Image = "organizacion"
    Barrita.Buttons("lista").Image = "lista"
    Barrita.Buttons("electo").Image = "electo"
    
    Barrita.Buttons("reporteorganizacion").Image = "reporteorganizacion"
    Barrita.Buttons("reportelista").Image = "reportelista"
    Barrita.Buttons("reporteelecto").Image = "reporteelecto"
    
    Barrita.Buttons("sale").Image = "sale"
    
    FrmProceso.Show vbModal
    'Call BasDatos.PUsuario(UsuarioActual())
    'Call PConectaPadron(True)
    
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
   StatusBar.Panels(1).Text = "SofJeov"
End Sub

Private Sub Form_Resize()
  ImgLogo.Move Me.Width / 2 - (ImgLogo.Width / 2), Me.Height / 2 - (ImgLogo.Height / 2)
  LblProceso.Move Me.Width / 2 - (LblProceso.Width / 2), ImgLogo.Top - 2000
End Sub

Private Sub MnuAcercade_Click()
  Call ShellAbout(Me.hwnd, "SofJeov", "JNE - Secretaria General" & vbCrLf & "Programador: Jonatan Abregu Chalco", FrmEntidad.Icon)
End Sub

Private Sub MnuBarra_Click()
  If Barrita.Visible = True Then
     Barrita.Visible = False
     MnuBarra.Checked = False
    Else
     Barrita.Visible = True
     MnuBarra.Checked = True
    End If
End Sub
Private Sub MnuBarraEstado_Click()
    If StatusBar.Visible = False Then
       MnuBarraEstado.Checked = True
       StatusBar.Visible = True
    Else
       MnuBarraEstado.Checked = False
       StatusBar.Visible = False
    End If
End Sub

Private Sub MnuConsultaCandidato_Click()
   FrmBuscaCandidato.Show vbModal
End Sub

Private Sub MnuConsultaJEE_Click()
   FrmConsultaJurado.Show vbModal
End Sub

Private Sub MnuDistrito_Click()
  FrmDistrito.Show vbModal
End Sub

Private Sub mnuElecciones_Click()

    frmEleccion.Show vbModal
    
End Sub

Private Sub MnuElectos_Click()
  FrmConsultaElecto.Show vbModal
End Sub
Private Sub MnuEntidad_Click()
   FrmEntidad.Show vbModal
End Sub

Private Sub MnuEstadoCandidato_Click()
  Glo.Consulta = "TipoEstadoCandidato"
  FrmClase.Show vbModal
End Sub

Private Sub MnuEstadoCandidatoElecto_Click()
  FrmEstadoCandidato.Show vbModal
End Sub

Private Sub MnuImpresora_Click()
   Cajacomun.ShowPrinter

End Sub
Private Sub MnuJurados_Click()
  FrmJurados.Show vbModal
End Sub

Private Sub MnuLista_Click()
  FrmLista.Show vbModal
End Sub

Private Sub MnuListas_Click()
  FrmConsultaLista.Show vbModal
End Sub

Private Sub MnuOrganizacion_Click()
 FrmOrganizacion.Show vbModal
End Sub

Private Sub MnuOrganizacionPolitica_Click()
  FrmConsultaOrganizacion.Show vbModal
End Sub

Private Sub MnuProvincia_Click()
  FrmProvincia.Show vbModal
End Sub

Private Sub MnuRegion_Click()
  FrmRegion.Show vbModal
End Sub

Private Sub MnuSalir_Click()
  Unload Me
  End
End Sub

Private Sub MnuTipoCandidato_Click()
  Glo.Consulta = "TipoCandidato"
  FrmClase.Show vbModal
End Sub

Private Sub MnuTipoIntegranteJurado_Click()
  Glo.Consulta = "TipoIntegranteJurado"
  FrmClase.Show vbModal
End Sub

Private Sub MnuTipoPersonero_Click()
  Glo.Consulta = "TipoPersonero"
  FrmClase.Show vbModal
End Sub

Private Sub MnuTipoProceso_Click()
  TConsulta.Tabla = Proceso
  FrmTipos.Show vbModal
End Sub



Private Sub StatusBar_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  
  StatusBar.Panels(1).Text = "Barra de estado"
End Sub
