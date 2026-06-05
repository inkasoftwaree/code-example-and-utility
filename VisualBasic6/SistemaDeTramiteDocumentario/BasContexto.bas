Attribute VB_Name = "BasContexto"
Option Explicit
Public Enum ETipoTabla
    Cargo
    Profesion
    Telefono
    EstadoCivil
    Pais
    Contrato
    
    'Otros
    TipoDocumento
    TipoCargo
    TipoMateria
    Procedencia
    Privilegio
    Estado
    TipoDocumentoGenerado
End Enum

Public Type TUsuario_
    Codigo As Integer
    NombreCompleto As String
    Area As String
    SubArea As String
End Type
Public TUsuario As TUsuario_

Public Type TPrivilegio_
    
    NuevoDocumento As Boolean
    RecepcionDocumentosDelArea As Boolean
    DocumentoAsignado As Boolean
    
    Mantenimiento As Boolean
    Configuracion As Boolean 'Personal y Configuracion
    
    VerDetalles As Boolean
    VerTodasLasAreas As Boolean
    Administrador As Boolean
    
End Type
Public TPrivilegio As TPrivilegio_


Public Type TDefecto_
    CodigoTipoExpediente As Integer
    CodigoEstado As Integer
    CodigoArea As Integer
    CodigoSubArea As Integer
    NombreSubArea As String
    Vista As String
End Type
Public TDefecto As TDefecto_
Type TCorreo_
    Host As String
    CorreoPara As String
    NombrePara As String
    CorreoCopiaPara As String
    NombreCopiaPara As String
End Type
Public TCorreo As TCorreo_
Type TSistema_
    SistemaOperativo As String
    VersionSistemaOperativo As Double
    CompiladoSistemaOperativo As String
    CodigoUsuarioMaquina As Integer 'Usuario de la Maquina
    CodigoNombreMaquina As Integer 'Nombre de la maquina
    NombreMaquina As String
    NombreUsuarioMaquina As String
    IP As String
    HostName As String
End Type
Public TSistema As TSistema_

Type TRatios_
    NombreEmpresa As String
    Direccion As String
    Telefono As String
    Web As String
    SMTP As String
End Type
Public TRatio As TRatios_
Public Const strFormatoFecha As String = "dd/MM/yyyy hh:mm:ss am/pm"

Public Sub MostrarError(lngError As ErrObject, strModulo As String, strFuncion As String)    ' As Error
    
    Dim strTexto As String
    
    strTexto = "Ubicación: " & strModulo & "." & strFuncion & Chr(10) + Chr(13) & _
    "Origen: " & lngError.Source & Chr(10) + Chr(13) & _
    "Número de Error: " & lngError.Number & Chr(10) + Chr(13) & _
    "Descripción: " & lngError.Description
    
    EnviaCorreo TUsuario.NombreCompleto, "Error", strTexto
    
    MsgBox (strTexto)
    
    Err.Clear
    
End Sub

Public Sub EnviaCorreo(strTipo As String, strAsunto As String, strMensaje As String)
    
    If (Trim(TCorreo.CorreoPara) = "" Or Trim(TCorreo.NombrePara) = "") = True Then
        Exit Sub
    End If
    
    With frmSendMail
        
        .txtHost = TCorreo.Host
        .txtSenderName = strTipo
        .txtSender = "documento@jne.gob.pe"
        .txtRecipient = TCorreo.CorreoPara
        .txtRecipientName = TCorreo.NombrePara
        .txtReplyToName = TCorreo.CorreoCopiaPara
        .txtReplyTo = TCorreo.NombreCopiaPara
        .txtSubject = strAsunto
        .txtMessage = strMensaje
        .Show vbModal
        .Visible = False
        .Acepto
        
    End With
    
    Dim objFunciones As ClsFunciones
    Set objFunciones = New ClsFunciones
    objFunciones.Espera (1)
    Set objFunciones = Nothing
    
    Unload frmSendMail
    
    Set frmSendMail = Nothing
    
End Sub

Public Sub VerReporte(objReporte As Object, strDetalle As String)
    
    objReporte.Sections("sección3").Controls("LblDireccion").Caption = TRatio.Direccion
    objReporte.Sections("sección3").Controls("LblTelefono").Caption = TRatio.Telefono
    objReporte.Sections("sección3").Controls("lblWeb").Caption = TRatio.Web
    
    objReporte.Sections("sección2").Controls("lblEmpresa").Caption = TRatio.NombreEmpresa
    objReporte.Sections("sección2").Controls("lblArea").Caption = TUsuario.SubArea
    
    objReporte.LeftMargin = 1000
    objReporte.RightMargin = 1000
    objReporte.TopMargin = 1000
    objReporte.BottomMargin = 1000
    objReporte.ReportWidth = 9700
    
    objReporte.Show vbModal
    
End Sub


