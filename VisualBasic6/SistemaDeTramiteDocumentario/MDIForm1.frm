VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H8000000C&
   Caption         =   "MDIForm1"
   ClientHeight    =   7950
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   10095
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSComctlLib.StatusBar StatusBar 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   7575
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Bevel           =   2
            Object.Width           =   352778
            MinWidth        =   352778
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.Toolbar Barrita 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   10095
      _ExtentX        =   17806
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
   Begin VB.Menu MnuSistema 
      Caption         =   "Archivo"
      Begin VB.Menu MnuEntidad 
         Caption         =   "Configuración"
      End
      Begin VB.Menu MnuPersonal 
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
      Begin VB.Menu MnuRecepcionSecretaria 
         Caption         =   "Recepción de Documentos"
      End
      Begin VB.Menu MnuDocumentoAsignado 
         Caption         =   "Documentos Asignados"
      End
      Begin VB.Menu MnuBusquedaDocumento 
         Caption         =   "Búsqueda de Documentos"
      End
   End
   Begin VB.Menu MnuMantenimiento 
      Caption         =   "&Mantenimiento"
      Begin VB.Menu MnuTipo 
         Caption         =   "Tipos"
         Begin VB.Menu MnuTipoDocumento 
            Caption         =   "Documento"
         End
         Begin VB.Menu MnuTipoCargo 
            Caption         =   "Cargos"
         End
         Begin VB.Menu MnuTipoMateria 
            Caption         =   "Materia"
         End
         Begin VB.Menu MnuPrivilegio 
            Caption         =   "Privilegio"
         End
         Begin VB.Menu MnuTipoArea 
            Caption         =   "Areas"
         End
         Begin VB.Menu MnuTipoEstado 
            Caption         =   "Estados"
         End
         Begin VB.Menu MnuTipoExpediente 
            Caption         =   "Expediente"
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
      Visible         =   0   'False
      Begin VB.Menu MnuUbicacion 
         Caption         =   "Ubicacion"
         Begin VB.Menu MnuReporteRegiones 
            Caption         =   "Regiones"
         End
         Begin VB.Menu MnuReporteProvincias 
            Caption         =   "Provincias"
         End
         Begin VB.Menu MnuReporteDistritos 
            Caption         =   "Distritos"
         End
      End
      Begin VB.Menu MnuConsultaJEE 
         Caption         =   "JEE"
      End
      Begin VB.Menu MnuOrganizacionPolitica 
         Caption         =   "Organizaciones Politicas"
         Begin VB.Menu MnuConsultaOrganizacionTipo 
            Caption         =   "Por Tipo"
         End
         Begin VB.Menu MnuConsultaOrganizacionUbicacion 
            Caption         =   "Por Ubicacion"
         End
         Begin VB.Menu MnuConsultaOrganizacionJEE 
            Caption         =   "Por JEE"
         End
         Begin VB.Menu MnuConsultaOrganizacionDenominacionIgual 
            Caption         =   "Con Denominacion Igual"
         End
         Begin VB.Menu MnuOrganizacionEstadistica 
            Caption         =   "Resumen por Region"
         End
         Begin VB.Menu MnuOrganizacionEstadisticaJEE 
            Caption         =   "Resumen por JEE"
         End
      End
      Begin VB.Menu MnuListas 
         Caption         =   "Listas"
      End
   End
   Begin VB.Menu MnuAcercade 
      Caption         =   "&?"
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Barrita_ButtonClick(ByVal Button As MSComctlLib.Button)
    
    Select Case Button.Key
        
    Case "nuevo":
        Dim FrmDocumento As FrmDocumento
        Set FrmDocumento = New FrmDocumento
        FrmDocumento.VerDetalles False
        FrmDocumento.Accion = Nada
        FrmDocumento.Show ' vbModal
        
    Case "recepcionsecretaria":
        Dim FrmRecepcionSecretaria As FrmRecepcionSecretaria
        Set FrmRecepcionSecretaria = New FrmRecepcionSecretaria
        FrmRecepcionSecretaria.Show vbModal
        
    Case "recepcion":
        Dim FrmBandeja1 As FrmBandeja1
        Set FrmBandeja1 = New FrmBandeja1
        FrmBandeja1.Show vbModal
        
    Case "archivo":
        Dim FrmReciente As FrmReciente
        Set FrmReciente = New FrmReciente
        FrmReciente.Show vbModal
        
    Case "busca":
        Dim FrmBusca As FrmBusca
        Set FrmBusca = New FrmBusca
        FrmBusca.TipoConsulta = ConsultaSinBandeja
        FrmBusca.Show vbModal
        
    Case "correo":
        Dim frmCorreo As frmSendMail
        Set frmCorreo = New frmSendMail
        frmSendMail.Show vbModal
        
    Case "salir":
        '             Dim objSeguridad As clsSeguridad
        '             Set objSeguridad = New clsSeguridad
        '             objSeguridad.CreaTabla (False)
        '             Set objSeguridad = Nothing
        End
        
    End Select
    
End Sub

Private Sub Barrita_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    ' StatusBar.Panels(0).Text = "Barra de herramientas"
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
    If ObjSeguridad.OmitirClave = True And ObjSeguridad.Ingreso(TSistema.NombreUsuarioMaquina, "", False) = True Then
        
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
    
End Sub




Private Sub Form_Resize()
    
    ImgLogo.Move Me.Width / 2 - (ImgLogo.Width / 2), Me.Height / 2 - (ImgLogo.Height / 2)
    
    
End Sub


Private Sub Image1_Click()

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
    Dim FrmBusca As FrmBusca
    Set FrmBusca = New FrmBusca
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
    Dim FrmDocumento As FrmDocumento
    Set FrmDocumento = New FrmDocumento
    FrmDocumento.VerDetalles False
    FrmDocumento.Accion = Nada
    FrmDocumento.Show vbModal
End Sub

Private Sub MnuPersonal_Click()
    Dim FrmPersonal As FrmPersonal
    Set FrmPersonal = New FrmPersonal
    FrmPersonal.Show vbModal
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

Private Sub MnuTipoArea_Click()
    Dim Frm As frmTipos_3
    Set Frm = New frmTipos_3
    Frm.Tabla Areas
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
    Frm.Tabla materia
    Frm.Show vbModal
End Sub

Private Sub MnuUsuario_Click()
    Dim FrmClave As FrmClave
    Set FrmClave = New FrmClave
    FrmClave.Show vbModal
End Sub


Public Sub ActualizarDocumentos()
    
    Barrita.Buttons("nuevo").Enabled = TPrivilegio.Nuevo_Documento
    MnuNuevoDocumento.Enabled = TPrivilegio.Nuevo_Documento
    
    Barrita.Buttons("recepcionsecretaria").Enabled = TPrivilegio.Recepcion_Documentos
    MnuRecepcionSecretaria.Enabled = TPrivilegio.Recepcion_Documentos
    
    Barrita.Buttons("recepcion").Enabled = TPrivilegio.Documentos_Asignados
    MnuDocumentoAsignado.Enabled = TPrivilegio.Documentos_Asignados
    
    MnuTipoCargo.Enabled = TPrivilegio.Configuracion
    MnuPrivilegio.Enabled = TPrivilegio.Configuracion
    MnuTipoArea.Enabled = TPrivilegio.Configuracion
    MnuEntidad.Enabled = TPrivilegio.Configuracion
    MnuPersonal.Enabled = TPrivilegio.Configuracion
    
    MnuTipoDocumento.Enabled = TPrivilegio.Mantenimiento
    
    MnuProcedencia.Enabled = TPrivilegio.Mantenimiento
    MnuTipoMateria.Enabled = TPrivilegio.Mantenimiento
    MnuTipoEstado.Enabled = TPrivilegio.Mantenimiento
    MnuTipoExpediente.Enabled = TPrivilegio.Mantenimiento
    
    StatusBar.Panels(1).Text = "" & TUsuario.NombreCompleto
    
    '    If Rs!MnuMantenimiento = "1" Then TPrivilegio.Mantenimiento = True Else TPrivilegio.Mantenimiento = False
    '    If Rs!mnuConfiguracion = "1" Then TPrivilegio.Configuracion = True Else TPrivilegio.Configuracion = False
    '
    '    If Rs!pGraba = "1" Then TPrivilegio.Grabar = True Else TPrivilegio.Grabar = False
    '    If Rs!pEdita = "1" Then TPrivilegio.Editar = True Else TPrivilegio.Editar = False
    '    If Rs!pElimina = "1" Then TPrivilegio.Eliminar = True Else TPrivilegio.Eliminar = False
    '    If Rs!pVerDetalles = "1" Then TPrivilegio.Ver_Detalles = True Else TPrivilegio.Ver_Detalles = False
    '    If Rs!pVerTodo = "1" Then TPrivilegio.Ver_Todo = True Else TPrivilegio.Ver_Todo = False
    '
End Sub


