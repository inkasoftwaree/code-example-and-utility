VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmPrincipal 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "Pantalla Principal"
   ClientHeight    =   8025
   ClientLeft      =   2910
   ClientTop       =   1830
   ClientWidth     =   9390
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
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
   ScaleHeight     =   8025
   ScaleWidth      =   9390
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command5 
      Caption         =   "Command5"
      Height          =   915
      Left            =   1125
      TabIndex        =   7
      Top             =   2250
      Width           =   3465
   End
   Begin VB.CommandButton Command4 
      Caption         =   "rsotelo"
      Height          =   1590
      Left            =   1125
      TabIndex        =   6
      Top             =   3150
      Width           =   2790
   End
   Begin VB.CommandButton Command3 
      Caption         =   "lbisso"
      Height          =   1365
      Left            =   4275
      TabIndex        =   5
      Top             =   825
      Width           =   4140
   End
   Begin VB.CommandButton Command2 
      Caption         =   "rramos"
      Height          =   915
      Left            =   6600
      TabIndex        =   4
      Top             =   2550
      Width           =   1290
   End
   Begin VB.CommandButton Command1 
      Caption         =   "jnava"
      Height          =   915
      Left            =   600
      TabIndex        =   3
      Top             =   1200
      Width           =   3015
   End
   Begin MSComctlLib.StatusBar StatusBar 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   7650
      Width           =   9390
      _ExtentX        =   16563
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            AutoSize        =   2
            Bevel           =   2
            Picture         =   "FrmPrincipal.frx":0442
            TextSave        =   "03:28 p.m."
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Bevel           =   2
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.Toolbar Barrita 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9390
      _ExtentX        =   16563
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "nuevo"
            Object.ToolTipText     =   "Nuevo Documento"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "recepcionsecretaria"
            Object.ToolTipText     =   "Recepción de Documentos"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "recepcion"
            Object.ToolTipText     =   "Documentos Asignados"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "busca"
            Object.ToolTipText     =   "Búsqueda de Documentos"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "correo"
            Object.ToolTipText     =   "Enviar correo"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "salir"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Label LblSMTP 
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblSMTP"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   495
      TabIndex        =   2
      Top             =   4815
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Image ImgLogo 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   3495
      Left            =   5100
      Picture         =   "FrmPrincipal.frx":0BBC
      Top             =   3825
      Visible         =   0   'False
      Width           =   3885
   End
   Begin VB.Menu MnuSistema 
      Caption         =   "Archivo"
      Begin VB.Menu mnuEntidad 
         Caption         =   "Configuración"
      End
      Begin VB.Menu mnuPersonal 
         Caption         =   "Personal"
      End
      Begin VB.Menu MnuRaya13 
         Caption         =   "-"
      End
      Begin VB.Menu MnuUsuario 
         Caption         =   "Cambiar Usuario"
      End
      Begin VB.Menu MnuImpresora 
         Caption         =   "Configurar Impresora"
      End
      Begin VB.Menu MnuRaya2 
         Caption         =   "-"
      End
      Begin VB.Menu MnuSalir 
         Caption         =   "Salir"
      End
   End
   Begin VB.Menu MnuVer 
      Caption         =   "Ver"
      Begin VB.Menu MnuBarra 
         Caption         =   "Ver Barra de Herramienta"
         Checked         =   -1  'True
      End
      Begin VB.Menu MnuBarraEstado 
         Caption         =   "Ver Barra de Estado"
         Checked         =   -1  'True
      End
   End
   Begin VB.Menu MnuTarea 
      Caption         =   "Tareas"
      Begin VB.Menu MnuNuevoDocumento 
         Caption         =   "Nuevo Documento"
         Shortcut        =   ^A
      End
      Begin VB.Menu mnuRecepcionSecretaria 
         Caption         =   "Recepción de Documentos"
      End
      Begin VB.Menu mnuDocumentoAsignado 
         Caption         =   "Documentos Asignados"
      End
      Begin VB.Menu mnuBusquedaDocumento 
         Caption         =   "Búsqueda de Documentos"
      End
   End
   Begin VB.Menu mnuMantenimiento 
      Caption         =   "&Mantenimiento"
      Begin VB.Menu mnuTipo 
         Caption         =   "Tipos"
         Begin VB.Menu mnuTipoDocumento 
            Caption         =   "Documento"
         End
         Begin VB.Menu mnuTipoDocumentoGenerado 
            Caption         =   "Documentos Generados"
         End
         Begin VB.Menu MnuTipoCargo 
            Caption         =   "Cargos"
         End
         Begin VB.Menu MnuTipoMateria 
            Caption         =   "Materia"
         End
         Begin VB.Menu mnuSubMateria 
            Caption         =   "Sub Materia"
         End
         Begin VB.Menu mnuOrgano 
            Caption         =   "Area"
         End
         Begin VB.Menu mnuUnidadOrganica 
            Caption         =   "Sub Area"
         End
         Begin VB.Menu MnuTipoEstado 
            Caption         =   "Estados"
         End
         Begin VB.Menu MnuTipoExpediente 
            Caption         =   "Expediente"
         End
         Begin VB.Menu MnuPrivilegio 
            Caption         =   "Privilegio"
         End
      End
      Begin VB.Menu MnuProcedencia 
         Caption         =   "Procedencias"
      End
      Begin VB.Menu MnuRaya3 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuRecurrente 
         Caption         =   "Recurrente"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu MnuReportes 
      Caption         =   "Reportes"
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
Dim ObjSeguridad As New clsSeguridad
Dim ret
Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long

Private Sub Barrita_ButtonClick(ByVal Button As MSComctlLib.Button)
    
    Select Case Button.Key
        
    Case "nuevo":
        
       
        FrmDocumento.Accion = Nada
        FrmDocumento.Show vbModal
        
    Case "recepcionsecretaria":
        
        FrmRecepcionSecretaria.Show vbModal
        
    Case "recepcion":
        
        FrmBandeja1.Show vbModal
        
    Case "archivo":
        
        FrmReciente.Show vbModal
        
    Case "busca":
        
        FrmBusca.TipoConsulta = ConsultaSinBandeja
        FrmBusca.Show vbModal
        
    Case "correo":
        
        frmSendMail.Show vbModal
        
    Case "salir":
        '             Dim objSeguridad As clsSeguridad
        '             Set objSeguridad = New clsSeguridad
        '             objSeguridad.CreaTabla (False)
        '             Set objSeguridad = Nothing
        End
        
    End Select
    
End Sub

Private Sub Barrita_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' StatusBar.Panels(0).Text = "Barra de herramientas"
End Sub

Private Sub Command1_Click()
    If ObjSeguridad.Usuario(True, "jnava", "jnava") = True Then
        FrmPrincipal.ActualizarDocumentos
    End If
End Sub





Private Sub Command2_Click()
    If ObjSeguridad.Usuario(True, "rramos", "rramos") = True Then
        FrmPrincipal.ActualizarDocumentos
    End If
End Sub

Private Sub Command3_Click()
    If ObjSeguridad.Usuario(True, "lbisso", "lbisso") = True Then
        FrmPrincipal.ActualizarDocumentos
    End If
End Sub

Private Sub Command4_Click()
    If ObjSeguridad.Usuario(True, "rsotelo", "rsotelo") = True Then
        FrmPrincipal.ActualizarDocumentos
    End If
End Sub



Private Sub Form_Load()
    
    If App.PrevInstance Then
        MsgBox "La aplicación ya está abierta"
        End
    End If
    
    Dim ObjSeguridad As clsSeguridad
    Set ObjSeguridad = New clsSeguridad
    Dim objFunciones As ClsFunciones
    Set objFunciones = New ClsFunciones
    objFunciones.QuitarMenuFormulario Me.hwnd
    Set objFunciones = Nothing
    
   
    Set ObjSeguridad = New clsSeguridad
    ObjSeguridad.Ratios
    ObjSeguridad.DatoComputador
    
    If ObjSeguridad.OmitirClave = True And ObjSeguridad.Usuario(False, TSistema.NombreUsuarioMaquina, "", False) = True Then
        
        
    Else
        
        FrmClave.Show vbModal
        
    End If
    
    ActualizarDocumentos
    
    Set ObjSeguridad = Nothing
    
    Barrita.ImageList = FrmDibujos.Image48
    Barrita.Buttons("nuevo").Image = "nuevo"
    Barrita.Buttons("recepcionsecretaria").Image = "recepcionarea"
    Barrita.Buttons("recepcion").Image = "bandeja"
    Barrita.Buttons("busca").Image = "busca"
    Barrita.Buttons("correo").Image = "correo"
    Barrita.Buttons("salir").Image = "sale"
    
    'Form1.Show
    'Ret = SetParent(Form1.hwnd, Me.hwnd)
    
End Sub
Private Sub Form_Resize()
    ImgLogo.Move Me.Width / 2 - (ImgLogo.Width / 2), Me.Height / 2 - (ImgLogo.Height / 2)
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

Private Sub MnuBusquedaDocumento_Click()
    FrmBusca.TipoConsulta = ConsultaSinBandeja
    FrmBusca.Show vbModal
End Sub

Private Sub MnuDocumentoAsignado_Click()
    FrmBandeja1.Show vbModal
End Sub

Private Sub MnuEntidad_Click()
    FrmConfiguracion.Show vbModal
End Sub

Private Sub MnuNuevoDocumento_Click()

    FrmDocumento.Accion = Nada
    FrmDocumento.Show vbModal
End Sub

Private Sub mnuOrgano_Click()
    Dim Frm As frmTipos_3
    Set Frm = New frmTipos_3
    Frm.Tabla Area
    Frm.Show vbModal
End Sub

Private Sub MnuPersonal_Click()
    Dim frmUsuario As frmUsuario
    Set frmUsuario = New frmUsuario
    frmUsuario.Show vbModal
End Sub

Private Sub MnuPrivilegio_Click()
    Dim Frm As FrmTipos_2
    Set Frm = New FrmTipos_2
    Frm.Tabla Privilegio
    Frm.Show vbModal
End Sub

Private Sub MnuProcedencia_Click()
    Dim Frm As FrmTipos_2
    Set Frm = New FrmTipos_2
    Frm.Tabla Procedencia
    Frm.Show vbModal
End Sub

Private Sub MnuRecepcionSecretaria_Click()
    Dim FrmRecepcionSecretaria As FrmRecepcionSecretaria
    Set FrmRecepcionSecretaria = New FrmRecepcionSecretaria
    FrmRecepcionSecretaria.Show vbModal
End Sub

Private Sub MnuSalir_Click()
    Unload Me
    End
End Sub



Private Sub mnuSubMateria_Click()
    Dim Frm As frmTipos_4
    Set Frm = New frmTipos_4
    Frm.EstablecerTabla SubMateria
    Frm.Show vbModal
End Sub

Private Sub MnuTipoCargo_Click()
    Dim Frm As FrmTipos_2
    Set Frm = New FrmTipos_2
    Frm.Tabla Cargo
    Frm.Show vbModal
End Sub

Private Sub MnuTipoDocumento_Click()
    Dim Frm As FrmTipos_2
    Set Frm = New FrmTipos_2
    Frm.Tabla TipoDocumento
    Frm.Show vbModal
End Sub

Private Sub mnuTipoDocumentoGenerado_Click()
    Dim Frm As FrmTipos_2
    Set Frm = New FrmTipos_2
    Frm.Tabla TipoDocumentoGenerado
    Frm.Show vbModal
End Sub

Private Sub MnuTipoEstado_Click()
    Dim Frm As FrmTipos_2
    Set Frm = New FrmTipos_2
    Frm.Tabla Estado
    Frm.Show vbModal
End Sub

Private Sub MnuTipoExpediente_Click()
    
    Dim Frm As frmTipoExpediente
    Set Frm = New frmTipoExpediente
    Frm.Show vbModal
    
End Sub

Private Sub MnuTipoMateria_Click()
    Dim Frm As FrmTipos_2
    Set Frm = New FrmTipos_2
    Frm.Tabla Materia
    Frm.Show vbModal
End Sub

Private Sub mnuUnidadOrganica_Click()
    Dim Frm As frmTipos_4
    Set Frm = New frmTipos_4
    Frm.EstablecerTabla (SubArea)
    Frm.Show vbModal
End Sub

Private Sub MnuUsuario_Click()
    Dim FrmClave As FrmClave
    Set FrmClave = New FrmClave
    FrmClave.Show vbModal
End Sub


Public Sub ActualizarDocumentos()
    
    Barrita.Buttons("nuevo").Enabled = TPrivilegio.NuevoDocumento
    MnuNuevoDocumento.Enabled = TPrivilegio.NuevoDocumento
    
    Barrita.Buttons("recepcionsecretaria").Enabled = TPrivilegio.RecepcionDocumentosDelArea
    mnuRecepcionSecretaria.Enabled = TPrivilegio.RecepcionDocumentosDelArea
            
    Barrita.Buttons("recepcion").Enabled = TPrivilegio.DocumentoAsignado
    Barrita.Buttons("busca").Enabled = TPrivilegio.DocumentoAsignado
    mnuDocumentoAsignado.Enabled = TPrivilegio.DocumentoAsignado
    mnuBusquedaDocumento.Enabled = TPrivilegio.DocumentoAsignado
    
    mnuMantenimiento.Enabled = TPrivilegio.Mantenimiento
    
    mnuPersonal.Enabled = TPrivilegio.Configuracion
    mnuEntidad.Enabled = TPrivilegio.Configuracion
    
    
    StatusBar.Panels(1).ToolTipText = "Click para enviar un mensaje"
    StatusBar.Panels(2).Text = TUsuario.SubArea & " : " & TUsuario.NombreCompleto
    

    '
End Sub

Private Sub StatusBar_PanelClick(ByVal Panel As MSComctlLib.Panel)
    If Panel.Index = 1 Then
        frmMensaje.Show vbModal
    End If
End Sub
