VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsConsulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Sub Proceso()
'
'  PConsulta 0, "SELECT nombre, email, web, smtp FROM Entidad"
'  If RsC.RecordCount <> 0 Then
'     Glo.ENTIDAD = "" & RsC!Nombre
'     Glo.WEB = "" & RsC!WEB
'     Glo.EMAIL = "" & RsC!EMAIL
'     FrmPrincipal.LblSMTP.Caption = "" & RsC!SMTP
'  End If
'  FrmPrincipal.Caption = Glo.ENTIDAD
  
End Sub
'
Function PUsuario(sNombre As String, sLogica As Boolean, Optional sClave As String = "") As Boolean

     Dim sCriterio As String
     'Desactivar tofos los menus

     FrmPrincipal.MnuEntidad.Enabled = False
     FrmPrincipal.MnuPersonal.Enabled = False
     FrmPrincipal.MnuNuevoDocumento.Enabled = False
     
     FrmPrincipal.MnuRecepcionSecretaria.Enabled = False
     FrmPrincipal.MnuBusquedaDocumento.Enabled = False
     FrmPrincipal.MnuDocumentoAsignado.Enabled = False

     FrmPrincipal.MnuMantenimiento.Enabled = False
     
     FrmPrincipal.Barrita.Buttons("nuevo").Enabled = False
     FrmPrincipal.Barrita.Buttons("recepcionsecretaria").Enabled = False
     FrmPrincipal.Barrita.Buttons("recepcion").Enabled = False
     FrmPrincipal.Barrita.Buttons("busca").Enabled = False

     FrmPrincipal.Barrita.Buttons("busca").Enabled = False

  sCriterio = " usuario = '" & sNombre & "' "
  If sLogica = True Then
     sCriterio = sCriterio & " AND clave = '" & sClave & "' "
  End If
  
  PUsuario = True
  
  sSql = "SELECT Personal.codigo AS codigo, Personal.idarea AS idarea, Privilegio.nombre AS privilegio, " & _
  "Personal.nombre + ' ' + apellidop + ' ' + apellidom AS nombre, Personal.foto AS foto, Personal.fotosino AS fotosino, " & _
  "Personal.usuario AS usuario, MnuNuevoDocumento, MnuRecepcionDocumento, MnuDocumentoAsignado, " & _
  "MnuBusquedaDocumento, MnuMantenimiento, MnuOrganizacion, MnuPersonal, PAdministrador, PEditarDocumento, PEliminaDocumento, " & _
  "PBusquedaArea, PEnviaArea, PVerTodo, Area.nombre AS area " & _
  "FROM Personal " & _
  "LEFT JOIN Privilegio ON Personal.idprivilegio = Privilegio.codigo " & _
  "LEFT JOIN Area ON Personal.idarea = Area.codigo " & _
  "WHERE ? "
  PConsulta 0, SQLParams(sSql, sCriterio)

  Glo.ADMINSITRADOR = 0
  Glo.EDITAR = 0
  Glo.BUSCATODO = 0
  Glo.ELIMINA = 0
  Glo.VERTODO = 0
  
  If RsC.RecordCount <> 0 Then
           
     Glo.TIPOUSUARIO = "" & RsC!privilegio
     Glo.IDUSUARIO = 0 & RsC!Codigo
     Glo.IDAREA = 0 & RsC!IDAREA
     Glo.AREA = "" & RsC!AREA
     Glo.USUARIO = "" & RsC!USUARIO
     Glo.NOMBREUSUARIO = "" & RsC!Nombre
     Glo.AREA = "" & RsC!AREA
     Glo.ADMINSITRADOR = 0 & RsC!PAdministrador
     Glo.EDITAR = 0 & RsC!PEditarDocumento
     Glo.ELIMINA = 0 & RsC!PEliminaDocumento
     Glo.BUSCATODO = 0 & RsC!PbusquedaArea
     Glo.VERTODO = 0 & RsC!PVerTodo
     
     FrmPrincipal.StatusBar.Panels(1).Text = "" & RsC!privilegio & " : " & RsC!Nombre
     
     If RsC!fotosino = "1" Then
        FrmPrincipal.ImgFoto.Visible = True
        FrmPrincipal.MnuFoto.Checked = True
       Else
        FrmPrincipal.ImgFoto.Visible = False
        FrmPrincipal.MnuFoto.Checked = False
     End If
     
     If RsC!MnuNuevoDocumento = "1" Then
        FrmPrincipal.MnuNuevoDocumento.Enabled = True
        FrmPrincipal.Barrita.Buttons("nuevo").Enabled = True
     End If
     
     If RsC!MnuRecepcionDocumento = "1" Then
        FrmPrincipal.MnuRecepcionSecretaria.Enabled = True
        FrmPrincipal.Barrita.Buttons("recepcionsecretaria").Enabled = True
     End If
     
     If RsC!MnuDocumentoAsignado = "1" Then
        FrmPrincipal.MnuDocumentoAsignado.Enabled = True
        FrmPrincipal.Barrita.Buttons("recepcion").Enabled = True
     End If
     
     If RsC!MnuBusquedaDocumento = "1" Then
        FrmPrincipal.MnuBusquedaDocumento.Enabled = True
        FrmPrincipal.Barrita.Buttons("busca").Enabled = True
     End If
     
     If RsC!MnuMantenimiento = "1" Then
        FrmPrincipal.MnuMantenimiento.Enabled = True
     End If
     
     If RsC!MnuOrganizacion = "1" Then
        FrmPrincipal.MnuEntidad.Enabled = True
     End If
     
     If RsC!MnuPersonal = "1" Then
        FrmPrincipal.MnuPersonal.Enabled = True
     End If
     
     'Ingresar Foto
     
     Set FrmPrincipal.ImgFoto.Picture = Nothing
   
     Dim loR As New Recordset
     Dim lnNumero, lnFichero
     Dim fl As Long, i As Long
     Dim Fragment As Long
     Dim Chunks
     Dim varChunk() As Byte


       lnFichero = FreeFile
       fl = RsC!FOTO.ActualSize
       If fl = 0 Then GoTo 10
       Open "pictemp" For Binary Access Write As lnFichero
       Chunks = fl \ 16384
       Fragment = fl Mod 16384
         ReDim varChunk(Fragment)
         varChunk() = RsC!FOTO.GetChunk(Fragment)
         Put lnFichero, , varChunk()
         For i = 1 To Chunks
             ReDim varChunk(16384)
             varChunk() = RsC!FOTO.GetChunk(16384)
             Put lnFichero, , varChunk()
         Next i
         
         FrmPrincipal.ImgFoto.Picture = LoadPicture("pictemp")
         
    
         Close lnFichero
            
         On Local Error Resume Next
         If Len(Dir$("pictemp")) Then
            Kill "pictemp"
         End If
         Err = 0
             
10:
     
    Else
     MsgBox ("Usuario no identificado")
     PUsuario = False
  End If
  
  RsC.Close
End Function

