Attribute VB_Name = "BasContexto"
Option Explicit
Public cUsuario As Collection
Type TUsuario_
    Codigo As Integer
    NombreCompleto As String
    IDArea As Integer
    IDSubArea As Integer
End Type
Public TUsuario As TUsuario_
Type TCorreo_
    Host As String
    CorreoPara As String
    NombrePara As String
    CorreoCopiaPara As String
    NombreCopiaPara As String
End Type
Public TCorreo As TCorreo_

Type TSistema_
    IP As String
    IDUsuarioMaquina As Integer
    IDNombreMaquina As Integer
    NombreMaquina As String
    UsuarioMaquina As String
    SistemaOperativo As String
End Type
Public TSistema As TSistema_

'Fin Tipo de datos por defecto

'Tipos de Tabla

Public Enum ETipoTabla
    tblTipoExpediente = 1
    tblMateria
    tblRegion
    tblProvincia
    tblDistrito
    tblJuzgado
    tblFiscalia
    tblSala
    tblInstitucion
    tblEstado
    tblNaturaleza
    tblProceso
    tblArea
    tblExpediente
End Enum
'Tipos de Tabla
Public Enum ECampo
    pikExpediente
    pikDemandante
    pikDemandado
    pikPartecivil
    pikDetalle
    '    pikTipo
    '    pikMateria
    '    pikJuzgado
    '    pikFiscalia
    '    pikSala
    '    pikEstado
End Enum
'Type Dato0
'    Pin As Boolean
'    ID As Double
'    IDD As Double
'    Valor As String
'    TipoDato As ETipoDato
'    TamañoDato As Integer
'    Tabla As ETabla
'    IDDefecto As Double
'    ValorDefecto As String
'End Type
'Public TConsulta As Dato0

Public Type tDefecto_
    
    PrivilegioAdministrador As Boolean
    PrivilegioActualizacion As Boolean 'Mantenimiento
    PrivilegioReporte As Boolean
    PrivilegioTribunalConstitucional As Boolean
    
    CodigoTipoPrograma As Byte  'Expediente Contitucional o Normal
    
    Titulo As String 'Titulo del Reporte
    Direccion As String 'Titulo del Reporte
    Web As String  'Titulo del Reporte
    Telefono  As String 'Titulo del Reporte
    
    Campos As String ' Campos a escoger para el reporte
    Encabezado As String ' De los titulos del reporte
    Encabezamiento As String
    PiePagina As String
    
End Type
Public tDefecto As tDefecto_

Public Sub MostrarError(lngError As ErrObject, strModulo As String, strFuncion As String, _
    Optional strDetalle As String = "")   ' As Error
    
    Dim strTexto As String
    
    strTexto = "Ubicación: " & strModulo & "." & strFuncion & Chr(10) + Chr(13) & _
    "Origen: " & lngError.Source & Chr(10) + Chr(13) & _
    "Número de Error: " & lngError.Number & Chr(10) + Chr(13) & _
    "Descripción: " & lngError.Description & Chr(10) + Chr(13) & _
    "Detalle: " & Chr(10) + Chr(13) & _
    strDetalle
    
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
        .txtSender = "dispensa@jne.gob.pe"
        .txtRecipient = TCorreo.CorreoPara
        .txtRecipientName = TCorreo.NombrePara
        .txtReplyToName = TCorreo.CorreoCopiaPara
        .txtReplyTo = TCorreo.NombreCopiaPara
        .txtSubject = strAsunto
        .txtMessage = strMensaje
        '.Show
        .Visible = False
        .Acepto
    End With
    
    Dim ObjFunciones As ClsFunciones
    Set ObjFunciones = New ClsFunciones
    ObjFunciones.Espera (1)
    Set ObjFunciones = Nothing
    
    Unload frmSendMail
    Set frmSendMail = Nothing
    
End Sub

Public Sub VerReporte(Reporte As Object, Optional bolImprimir As Boolean = False)
    
    Reporte.LeftMargin = 1000
    Reporte.RightMargin = 1000
    Reporte.TopMargin = 1000
    Reporte.BottomMargin = 1000
    Reporte.ReportWidth = 9700
    If bolImprimir = False Then
        Reporte.Show 1
    ElseIf bolImprimir = True Then
        Dim lngRes As Long
        lngRes = Reporte.PrintReport(False, rptRangeAllPages, 1, 2)
        Unload Reporte
    End If
    
    'Dim o As DataReport
    'o.PrintReport False, rptRangeAllPages
    
End Sub

