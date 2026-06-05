Attribute VB_Name = "BasConsulta"
Option Explicit
Dim SqlLista As String, SqlOrganizacion As String, SqlCandidato As String

Public Sub PWord(sCodigo As Double)
  Dim WordApp As Word.Application
  Screen.MousePointer = vbHourglass

    If RShape.State = adStateOpen Then RShape.Close
    sSql = "SELECT Documento.codigo AS Codigo, Documento.fechaingreso AS fechaingreso, " & _
    "Documento.expediente AS Expediente, YEAR(Documento.año) AS Año, " & _
    "Documento.escritonumero AS escritonumero, Documento.escritoletra AS escritoletra, Documento.procedencia AS procedencia, " & _
    "TipoMateria.nombre AS Materia, Region.nombre as Region, Provincia.nombre as Provincia, " & _
    "Distrito.nombre as Distrito, Documento.direccion AS direccion, " & _
    "TipoDocumento.nombre AS Tipo, Documento.numero AS numero, Documento.recurrente AS recurrente, " & _
    "Documento.Asunto AS asunto, Documento.observacion AS observacion, Documento.folios AS folios, Documento.cargo AS cargo, " & _
    "Documento.le AS le, Documento.fechaingreso AS fechaingreso, " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
    "Documento.fechaenvio AS fechaenvio, " & _
    "CASE WHEN Documento.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado, " & _
    "Documento.idarea AS idarea, TipoArea.nombre AS area, Documento.recepcion AS fecharecepcion, " & _
    "Documento.observacion AS observacion " & _
    "FROM Documento LEFT JOIN Region ON Documento.idregion = Region.codigo " & _
    "LEFT JOIN Provincia ON Documento.idprovincia = Provincia.codigo " & _
    "LEFT JOIN Distrito ON Documento.iddistrito = Distrito.codigo " & _
    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    "LEFT JOIN TipoMateria ON Documento.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN TipoArea ON Documento.idarea = TipoArea.codigo " & _
    "LEFT JOIN Personal ON Documento.idtiene = Personal.codigo " & _
    "LEFT JOIN Estado ON Documento.idestado = Estado.codigo " & _
    "WHERE Documento.expediente = '?' AND YEAR (Documento.año) = '?' " & _
    "ORDER BY Documento.escritonumero, Documento.escritoletra "
    RShape.Source = SQLParams(sSql, sCodigo)
    RShape.Open

    Set WordApp = New Word.Application
    WordApp.Visible = True

    WordApp.Documents.Add
    WordApp.Selection.Font.name = "ARIAL"

    WordApp.Selection.Text = "Expediente: "
    WordApp.Selection.Font.Bold = True
    WordApp.Selection.EndOf
    WordApp.Selection.Text = "" & RShape!Expediente & "    "
    WordApp.Selection.Font.Bold = False
    WordApp.Selection.EndOf
    WordApp.Selection.Text = "Escrito: "
    WordApp.Selection.Font.Bold = True
    WordApp.Selection.EndOf
    WordApp.Selection.Text = "" & RShape!Escrito
    WordApp.Selection.Font.Bold = False
    WordApp.Selection.EndOf
    WordApp.Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph

    WordApp.Selection.Text = "" & UCase(RShape!tipo & "   " & RShape!NUMERO)
    WordApp.Selection.Font.Bold = True
    WordApp.Selection.EndOf
    WordApp.Selection.EndOf
    WordApp.Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph

    WordApp.Selection.Text = "Región: "
    WordApp.Selection.Font.Bold = True
    WordApp.Selection.EndOf
    WordApp.Selection.Text = "" & RShape!Region & "   "
    WordApp.Selection.Font.Bold = False
    WordApp.Selection.EndOf

    WordApp.Selection.Text = "Provincia: "
    WordApp.Selection.Font.Bold = True
    WordApp.Selection.EndOf
    WordApp.Selection.Text = "" & RShape!Provincia & "   "
    WordApp.Selection.Font.Bold = False
    WordApp.Selection.EndOf

    WordApp.Selection.Text = "Distrito: "
    WordApp.Selection.Font.Bold = True
    WordApp.Selection.EndOf
    WordApp.Selection.Text = "" & RShape!Distrito
    WordApp.Selection.Font.Bold = False
    WordApp.Selection.EndOf
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph

    WordApp.Selection.Text = "Recurrente: "
    WordApp.Selection.Font.Bold = True
    WordApp.Selection.EndOf
    WordApp.Selection.Text = "" & RShape!Recurrente
    WordApp.Selection.Font.Bold = False
    WordApp.Selection.EndOf
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph

    WordApp.Selection.Text = "Asunto: "
    WordApp.Selection.Font.Bold = True
    WordApp.Selection.EndOf
    WordApp.Selection.TypeParagraph
    WordApp.Selection.Text = "             " & RShape!Asunto
    WordApp.Selection.Font.Bold = False
    WordApp.Selection.EndOf

    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph
    WordApp.Selection.TypeParagraph

   If RShape.State = adStateOpen Then RShape.Close
    sSql = "SELECT Adjunto.iddocumento AS codigo, " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS Responsable, " & _
    "Adjunto.detalle AS detalle " & _
    "FROM Adjunto LEFT JOIN Personal ON Adjunto.ingreso = Personal.codigo " & _
    "ORDER BY codigo"
    RShape.Source = SQLParams(sSql, sCodigo)
    RShape.Open
    If RShape.RecordCount <> 0 Then
       RShape.MoveFirst
          For I = 0 To RShape.RecordCount - 1
              WordApp.Selection.Text = "de: "
              WordApp.Selection.Font.Bold = True
              WordApp.Selection.EndOf
              WordApp.Selection.Text = "" & RShape!responsable & "   "
              WordApp.Selection.Font.Bold = False
              WordApp.Selection.EndOf
              WordApp.Selection.TypeParagraph

              WordApp.Selection.Text = "Detalle: "
              WordApp.Selection.Font.Bold = True
              WordApp.Selection.EndOf
              WordApp.Selection.Text = "" & RShape!DETALLE & "   "
              WordApp.Selection.Font.Bold = False
              WordApp.Selection.EndOf
              WordApp.Selection.TypeParagraph
              WordApp.Selection.TypeParagraph


              RShape.MoveNext

          Next I
    End If

    Screen.MousePointer = vbDefault

End Sub







Public Sub PConsultaLotes(Optional sCriterio As String)

 sSql = "SELECT TipoExpediente.nombre AS Tipo_Expediente, " & _
 "CASE WHEN TipoExpediente.expediente = '1' THEN " & _
 "TipoExpediente.detalle + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año " & _
 "ELSE TipoExpediente.detalle + '-' + Procedencia.nombre END AS Expediente, " & _
 "TipoMateria.nombre AS materia, Expediente.fechaingreso AS fechaingresoexpediente, " & _
 "Ubigeo.region as Region, Ubigeo.provincia as Provincia, Ubigeo.distrito as Distrito, " & _
 "REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) AS escritonumero, " & _
 "Documento.escritoletra AS escritoletra, " & _
 "TipoDocumento.nombre AS tipo, Documento.numero AS numero,  " & _
 "Documento.recurrente AS recurrente, 'DNI ' + Documento.le AS le, Documento.cargo AS cargo, " & _
 "Documento.asunto AS Asunto, Documento.fechaingreso AS Fecha_Ingreso " & _
 "FROM Documento " & _
 "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
 "LEFT JOIN Personal ON Documento.ingreso = Personal.codigo " & _
 "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
 "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
 "LEFT JOIN Procedencia ON Expediente.idprocedencia = Procedencia.codigo " & _
 "LEFT JOIN TipoArea ON Expediente.idarearecepcion = TipoArea.codigo " & _
 "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
 "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
 "WHERE Documento.codigo <> 0   ? " & _
 "ORDER BY Expediente.año, Expediente.expediente, Expediente.escritonumero, Expediente.escritoletra "
 sSql = SQLParams(sSql, sCriterio)

  Dim Conexion As String, LoExcel As Object, Libro As Object

   Set LoExcel = CreateObject("Excel.Application")
   Set Libro = LoExcel.Workbooks.Add

   Conexion = "ODBC;DRIVER=SQL Server;SERVER=SERVANTIV\DISPENSA" & _
   ";UID=td;PWD=TRAMIDOCJNE2003;DATABASE=td"

   With Libro.ActiveSheet.QueryTables.Add(Connection:=Conexion, _
        Destination:=Libro.ActiveSheet.Cells(1, 1), SQL:=sSql)
       .Refresh
   End With

   LoExcel.Visible = True

   LoExcel.ActiveWorkbook.Activate

End Sub
Public Sub PHistoria(sCodigo As Double, Optional sVerTodo As Integer = 0)
 Dim SqlDocumento As String, SqlEnvio As String, SqlRecepcion As String, ResponsableEscrito As String

  ResponsableEscrito = " LEFT JOIN Personal ON Documento.idtiene = Personal.codigo "
  If sVerTodo = 0 Then
     ResponsableEscrito = " LEFT JOIN Personal ON Documento.ingreso = Personal.codigo "
  End If

   If RShape.State = adStateOpen Then RShape.Close

   SqlDocumento = "SELECT Documento.codigo AS Codigo, Documento.fechaingreso AS fechaingreso, " & _
   "Expediente.expediente AS expediente, Expediente.año AS año, Procedencia.nombre AS procedencia, " & _
   "Documento.escritonumero AS escritonumero, Documento.escritoletra AS escritoletra, " & _
   "Ubigeo.region as Region, Ubigeo.provincia as Provincia, Ubigeo.distrito as Distrito, " & _
   "TipoMateria.nombre AS Materia, Documento.direccion AS direccion, " & _
   "TipoDocumento.nombre AS Tipo, Documento.numero AS numero, Documento.recurrente AS recurrente, " & _
   "Documento.Asunto AS asunto, Documento.observacion AS observacion, Documento.folios AS folios, " & _
   "Documento.cargo AS cargo, Documento.le AS le, Documento.fechaingreso AS fechaingreso, " & _
   "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
   "Documento.fechaenvio AS fechaenvio, " & _
   "CASE WHEN Documento.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado, " & _
   "Documento.idarea AS idarea, TipoArea.nombre AS area, Documento.recepcion AS fecharecepcion, " & _
   "Documento.observacion AS observacion " & _
   "FROM Documento LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
   "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
   "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
   "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
   "LEFT JOIN TipoArea ON Documento.idarea = TipoArea.codigo " & _
   ResponsableEscrito & _
   "LEFT JOIN Estado ON Documento.idestado = Estado.codigo " & _
   "WHERE Documento.codigo = '?' "
   SqlDocumento = SQLParams(SqlDocumento, sCodigo)

   SqlEnvio = "SELECT Movimiento.iddocumento AS codigo, Movimiento.codigo AS idmovimiento, " & _
   "Movimiento.fechaenvio AS fechaenvio, " & _
   "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsableenvio, " & _
   "TipoArea.nombre AS arearesponsable, " & _
   "CASE WHEN Movimiento.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado " & _
   "FROM Movimiento " & _
   "LEFT JOIN Personal ON Movimiento.idenvio = Personal.codigo " & _
   "LEFT JOIN TipoArea ON Personal.idarea = TipoArea.codigo " & _
   "LEFT JOIN Estado ON Movimiento.idestado = Estado.codigo " & _
   "ORDER BY Movimiento.codigo "

   SqlRecepcion = "SELECT Movimiento.iddocumento AS codigo, Movimiento.codigo AS idmovimiento, " & _
   "Movimiento.fecharecepcion AS fecharecepcion, " & _
   "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsablerecepcion, " & _
   "TipoArea.nombre AS arearesponsable, " & _
   "CASE WHEN Movimiento.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado " & _
   "FROM Movimiento " & _
   "LEFT JOIN Personal ON Movimiento.idrecepciona = Personal.codigo " & _
   "LEFT JOIN TipoArea ON Personal.idarea = TipoArea.codigo " & _
   "LEFT JOIN Estado ON Movimiento.idestado = Estado.codigo " & _
   "ORDER BY Movimiento.codigo "

   sSql = "SHAPE {" & SqlDocumento & "} AS DOCUMENTO " & _
   "APPEND (( SHAPE {" & SqlEnvio & "} AS ENVIO " & _
   "APPEND ({ " & SqlRecepcion & "} AS RECEPCION " & _
   "RELATE idmovimiento TO idmovimiento)) " & _
   "RELATE codigo TO codigo) "

   RShape.Source = SQLParams(sSql, sCodigo)
   RShape.Open

   Set RepEscrito.DataSource = RShape

    RepEscrito.Sections("sección6").Controls("TxtExpediente").DataField = "Expediente"
    RepEscrito.Sections("sección6").Controls("TxtMateria").DataField = "materia"
    RepEscrito.Sections("sección6").Controls("TxtEscritoNumero").DataField = "escritonumero"
    RepEscrito.Sections("sección6").Controls("TxtEscritoLetra").DataField = "escritoletra"
    RepEscrito.Sections("sección6").Controls("TxtProcedencia").DataField = "procedencia"
    RepEscrito.Sections("sección6").Controls("TxtTipo").DataField = "tipo"
    RepEscrito.Sections("sección6").Controls("TxtNumero").DataField = "numero"
    RepEscrito.Sections("sección6").Controls("TxtRecurrente").DataField = "recurrente"
    RepEscrito.Sections("sección6").Controls("TxtLE").DataField = "le"
    RepEscrito.Sections("sección6").Controls("TxtCargo").DataField = "cargo"
    RepEscrito.Sections("sección6").Controls("TxtRegion").DataField = "region"
    RepEscrito.Sections("sección6").Controls("TxtProvincia").DataField = "provincia"
    RepEscrito.Sections("sección6").Controls("TxtDistrito").DataField = "distrito"
    RepEscrito.Sections("sección6").Controls("TxtDireccion").DataField = "direccion"
    RepEscrito.Sections("sección6").Controls("TxtAsunto").DataField = "asunto"
    RepEscrito.Sections("sección6").Controls("TxtObservacion").DataField = "observacion"
    RepEscrito.Sections("sección6").Controls("TxtFolios").DataField = "folios"
    RepEscrito.Sections("sección6").Controls("TxtResponsable").DataField = "Responsable"
    RepEscrito.Sections("sección6").Controls("TxtFechaRecepcionResponsable").DataField = "FechaRecepcion"
    RepEscrito.Sections("sección6").Controls("TxtFechaIngreso").DataField = "Fechaingreso"
    RepEscrito.Sections("sección6").Controls("TxtArea").DataField = "area"

    RepEscrito.Sections("sección6").Controls("TxtEstadoEscrito").DataField = "Estado"

    RepEscrito.Sections("sección8").Controls("TxtFechaEnvio").DataMember = "ENVIO"
    RepEscrito.Sections("sección8").Controls("TxtFechaEnvio").DataField = "fechaenvio"
    RepEscrito.Sections("sección8").Controls("TxtResponsableEnvio").DataMember = "ENVIO"
    RepEscrito.Sections("sección8").Controls("TxtResponsableEnvio").DataField = "responsableenvio"
    RepEscrito.Sections("sección8").Controls("TxtEstado").DataMember = "ENVIO"
    RepEscrito.Sections("sección8").Controls("TxtEstado").DataField = "estado"

    RepEscrito.Sections("sección1").Controls("TxtFechaRecepcion").DataMember = "RECEPCION"
    RepEscrito.Sections("sección1").Controls("TxtFechaRecepcion").DataField = "fecharecepcion"
    RepEscrito.Sections("sección1").Controls("TxtResponsableRecepcion").DataMember = "RECEPCION"
    RepEscrito.Sections("sección1").Controls("TxtResponsableRecepcion").DataField = "responsablerecepcion"

    If sVerTodo = 0 Then


       RepEscrito.Sections("sección6").Controls("LblEObservacion").Visible = False
       RepEscrito.Sections("sección6").Controls("TxtObservacion").Visible = False

       RepEscrito.Sections("sección6").Controls("Lbl1").Visible = False
       RepEscrito.Sections("sección6").Controls("Lbl2").Visible = False
       RepEscrito.Sections("sección6").Controls("Lbl3").Visible = False

       RepEscrito.Sections("sección6").Controls("TxtArea").Visible = False
       RepEscrito.Sections("sección6").Controls("TxtFechaRecepcionResponsable").Visible = False
       RepEscrito.Sections("sección6").Controls("TxtEstadoEscrito").Visible = False

       RepEscrito.Sections("sección1").Visible = False
       RepEscrito.Sections("sección8").Visible = False


    End If

    On Error Resume Next
       Call BasImprimir.VerReporte(RepEscrito, "")
    On Error GoTo 0
End Sub
'Public Sub PAlerta(sCodigo As Double)
 'If RsB.State = adStateOpen Then RsB.Close
 'sSql = "SELECT Movimiento.codigo AS codigo FROM Movimiento " & _
 '"WHERE Movimiento.recibido = 0 AND (Movimiento.idrecepciona = '?')"
 'RsB.Source = SQLParams(sSql, Glo.IDUSUARIO)
 'RsB.Open
 'If RsB.RecordCount <> 0 Then
 '   FrmPrincipal.Caption = Glo.ENTIDAD & " - " & Glo.AREA & "<NUEVO MENSAJE>"
  '  Else
  '  FrmPrincipal.Caption = Glo.ENTIDAD & " - " & Glo.AREA
 'End If
 'RsB.Close
'End Sub



Public Sub PExcel(sCodigo As Double)

   Dim ObjExcel As Excel.Application


    ' With objexcel.ActiveSheet
       '   lbl.Caption = .Cells.Value(1, 1)
     'End With


  sSql = "SELECT COUNT(Documento.codigo) AS total FROM Documento WHERE Documento.idexpediente =  '?' "
  PConsulta 0, SQLParams(sSql, sCodigo)
  If RsC.RecordCount <> 0 Then
     If RsC!total = 0 Then
        Exit Sub

     End If

  End If
  RsC.Close


   Set ObjExcel = New Excel.Application
   ObjExcel.Visible = True
   ObjExcel.SheetsInNewWorkbook = 1
   ObjExcel.Workbooks.Add
   'Set ObjExcel = Nothing


  sSql = "SELECT REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) AS expediente, " & _
  "Expediente.año AS Año, Expediente.procedencia AS procedencia, TipoMateria.nombre AS Materia, " & _
  "Region.nombre as Region, Provincia.nombre as Provincia, Distrito.nombre as Distrito, " & _
  "Expediente.informe AS informe, Expediente.acuerdo AS acuerdo, Expediente.observacion AS observacion " & _
  "FROM Expediente " & _
  "LEFT JOIN Region ON Expediente.idregion = Region.codigo " & _
  "LEFT JOIN Provincia ON Expediente.idprovincia = Provincia.codigo " & _
  "LEFT JOIN Distrito ON Expediente.iddistrito = Distrito.codigo " & _
  "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
  "WHERE Expediente.codigo = '?' ORDER BY Expediente.fechaingreso DESC"
  PConsulta 0, SQLParams(sSql, sCodigo)

  If RsC.RecordCount <> 0 Then
     ObjExcel.Sheets(1).Cells(1, 1) = "EXPEDIENTE "
     ObjExcel.Sheets(1).Cells(1, 2) = RsC!Expediente & "-" & RsC!AÑO
     ObjExcel.Sheets(1).Cells(1, 2).Font.Bold = True
     ObjExcel.Sheets(1).Cells(2, 1) = "MATERIA "
     ObjExcel.Sheets(1).Cells(2, 2) = "" & RsC!materia
     ObjExcel.Sheets(1).Cells(2, 2).Font.Bold = True

     ObjExcel.Sheets(1).Cells(4, 1) = "REGION "
     ObjExcel.Sheets(1).Cells(4, 2) = "" & RsC!Region
     ObjExcel.Sheets(1).Cells(4, 2).Font.Bold = True
     ObjExcel.Sheets(1).Cells(5, 1) = "PROVINCIA "
     ObjExcel.Sheets(1).Cells(5, 2) = "" & RsC!Provincia
     ObjExcel.Sheets(1).Cells(5, 2).Font.Bold = True
     ObjExcel.Sheets(1).Cells(6, 1) = "DISTRITO"
     ObjExcel.Sheets(1).Cells(6, 2) = "" & RsC!Distrito
     ObjExcel.Sheets(1).Cells(6, 2).Font.Bold = True

     ObjExcel.Sheets(1).Cells(8, 1) = "INFORME"
     ObjExcel.Sheets(1).Cells(8, 2) = "" & RsC!INFORME
     ObjExcel.Sheets(1).Cells(8, 2).Font.Bold = True

     ObjExcel.Sheets(1).Cells(9, 1) = "ACUERDO"
     ObjExcel.Sheets(1).Cells(9, 2) = "" & RsC!ACUERDO
     ObjExcel.Sheets(1).Cells(9, 2).Font.Bold = True

     ObjExcel.Sheets(1).Cells(10, 1) = "OBSERVACION"
     ObjExcel.Sheets(1).Cells(10, 2) = "" & RsC!Observacion
     ObjExcel.Sheets(1).Cells(10, 2).Font.Bold = True

  End If

 sSql = "SELECT REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) AS expediente, " & _
 "Expediente.año AS año, Expediente.procedencia AS procedencia, " & _
 "REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) AS escritonumero, " & _
 "Documento.escritoletra AS escritoletra, TipoMateria.nombre AS Materia, " & _
 "Documento.direccion AS direccion, TipoDocumento.nombre AS Tipo, Documento.numero AS numero, " & _
 "Documento.recurrente AS recurrente, Documento.cargo AS cargo, Documento.le AS le,  " & _
 "Documento.Asunto AS asunto, Documento.folios AS folios, " & _
 "Documento.observacion AS observacion, Documento.nota AS nota " & _
 "FROM Documento LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
 "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
 "LEFT JOIN TipoMateria ON Documento.idmateria = TipoMateria.codigo " & _
 "WHERE Documento.idexpediente = '?' ORDER BY Documento.escritonumero DESC, Documento.escritoletra "
 PConsulta 0, SQLParams(sSql, sCodigo)

 ObjExcel.Sheets(1).Cells(12, 1) = "ESCRITO"
 ObjExcel.Sheets(1).Cells(12, 1).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 1).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 1).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 1).ColumnWidth = 14

 ObjExcel.Sheets(1).Cells(12, 2) = "SUMILLA"
 ObjExcel.Sheets(1).Cells(12, 2).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 2).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 2).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 3).ColumnWidth = 15

 ObjExcel.Sheets(1).Cells(12, 3) = "DOCUMENTO"
 ObjExcel.Sheets(1).Cells(12, 3).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 3).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 3).Interior.ColorIndex = 15


 ObjExcel.Sheets(1).Cells(12, 4) = "RECURRENTE"
 ObjExcel.Sheets(1).Cells(12, 4).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 4).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 4).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 4).ColumnWidth = 30

 ObjExcel.Sheets(1).Cells(12, 5) = "ASUNTO"
 ObjExcel.Sheets(1).Cells(12, 5).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 5).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 5).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(I, 5).ColumnWidth = 55
  If RsC.RecordCount <> 0 Then
   RsC.MoveFirst
     For I = 13 To RsC.RecordCount + 13 - 1
     ObjExcel.Sheets(1).Cells(I, 1) = "" & RsC!ESCRITONUMERO & "-" & RsC!ESCRITOLETRA
     ObjExcel.Sheets(1).Cells(I, 1).Borders.LineStyle = 1

     ObjExcel.Sheets(1).Cells(I, 2) = "" & RsC!materia
     ObjExcel.Sheets(1).Cells(I, 2).Borders.LineStyle = 1

     ObjExcel.Sheets(1).Cells(I, 3) = "" & RsC!tipo & " " & RsC!NUMERO
     ObjExcel.Sheets(1).Cells(I, 3).Borders.LineStyle = 1
     ObjExcel.Sheets(1).Cells(I, 3).WrapText = True

     ObjExcel.Sheets(1).Cells(I, 4) = "" & RsC!Recurrente & " " & RsC!Cargo
     ObjExcel.Sheets(1).Cells(I, 4).Borders.LineStyle = 1
     ObjExcel.Sheets(1).Cells(I, 4).WrapText = True

     ObjExcel.Sheets(1).Cells(I, 5) = "" & RsC!Asunto
     ObjExcel.Sheets(1).Cells(I, 5).Borders.LineStyle = 1
     ObjExcel.Sheets(1).Cells(I, 5).WrapText = True

     RsC.MoveNext
     Next I
  End If


End Sub





Public Sub PHistoriaEscritoo(Optional sCodigo As Double, Optional Excel As Boolean = False)
  Dim sSqlExpediente As String, sSqlEnvio As String, sSqlRecepcion As String
  If RShape.State = adStateOpen Then RShape.Close


  sSqlExpediente = "SELECT Expediente.codigo AS Codigo, Expediente.fechaingreso AS fechaingreso, " & _
  "CASE WHEN Expediente.expediente <> 0 THEN REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + ' - ' + Expediente.año " & _
  "ELSE Expediente.procedencia END AS Expediente, TipoMateria.nombre AS MateriaEscrito,  " & _
  "#TipoMateria.nombre AS MateriaExpediente, Region.nombre as Region, Provincia.nombre as Provincia, " & _
  "Distrito.nombre as Distrito, Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
  "REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) AS escritonumero, " & _
  "Documento.escritoletra AS escritoletra, TipoMateria.nombre AS MateriaEscrito, TipoMateria.nombre AS MateriaEscrito, " & _
  "Documento.direccion AS direccion, TipoDocumento.nombre AS Tipo, Documento.numero AS numero, " & _
  "Documento.recurrente AS recurrente, Documento.cargo AS cargo, Documento.le AS le, " & _
  "Documento.Asunto AS asunto, Documento.folios AS folios, Expediente.Recepcion AS fecharecepcion, " & _
  "Documento.observacion AS observacion, " & _
  "CASE WHEN Expediente.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado, " & _
  "TipoArea.nombre AS area  " & _
  "FROM Documento LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
  "LEFT JOIN Region ON Expediente.idregion = Region.codigo " & _
  "LEFT JOIN Provincia ON Expediente.idprovincia = Provincia.codigo " & _
  "LEFT JOIN Distrito ON Expediente.iddistrito = Distrito.codigo " & _
  "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
  "LEFT JOIN #TipoMateria ON Documento.idmateria = #TipoMateria.codigo " & _
  "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
  "LEFT JOIN TipoArea ON Expediente.idarea = TipoArea.codigo " & _
  "LEFT JOIN Personal ON Expediente.idtiene = Personal.codigo " & _
  "LEFT JOIN Estado ON Expediente.idestado = Estado.codigo " & _
  "WHERE Documento.codigo = '?' "
  sSqlExpediente = SQLParams(sSqlExpediente, sCodigo)



  sSqlEnvio = "SELECT MovimientoExpediente.idexpediente AS codigo, MovimientoExpediente.codigo AS idmovimiento, " & _
  "MovimientoExpediente.fechaenvio AS fechaenvio, " & _
  "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsableenvio, " & _
  "TipoArea.nombre AS arearesponsable, " & _
  "CASE WHEN MovimientoExpediente.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado " & _
  "FROM MovimientoExpediente " & _
  "LEFT JOIN Personal ON MovimientoExpediente.idenvio = Personal.codigo " & _
  "LEFT JOIN TipoArea ON Personal.idarea = TipoArea.codigo " & _
  "LEFT JOIN Estado ON MovimientoExpediente.idestado = Estado.codigo " & _
  "ORDER BY MovimientoExpediente.codigo "

  sSqlRecepcion = "SELECT MovimientoExpediente.idexpediente AS codigo, MovimientoExpediente.codigo AS idmovimiento, " & _
  "MovimientoExpediente.fecharecepcion AS fecharecepcion, " & _
   "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsablerecepcion, " & _
   "TipoArea.nombre AS arearesponsable, " & _
   "CASE WHEN MovimientoExpediente.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado " & _
   "FROM MovimientoExpediente " & _
   "LEFT JOIN Personal ON MovimientoExpediente.idrecepciona = Personal.codigo " & _
   "LEFT JOIN TipoArea ON Personal.idarea = TipoArea.codigo " & _
   "LEFT JOIN Estado ON MovimientoExpediente.idestado = Estado.codigo " & _
   "ORDER BY MovimientoExpediente.codigo "


   sSql = "SHAPE {" & sSqlExpediente & "} AS DOCUMENTO " & _
   "APPEND (( SHAPE {" & sSqlEnvio & "} AS ENVIO " & _
   "APPEND ({ " & sSqlRecepcion & "} AS RECEPCION " & _
   "RELATE idmovimiento TO idmovimiento)) " & _
   "RELATE codigo TO codigo) "

  RShape.Source = SQLParams(sSql, sCodigo)
  RShape.Open

  Set RepEscrito.DataSource = RShape

  RepEscrito.Sections("sección6").Controls("TxtExpediente").DataField = "Expediente"
  RepEscrito.Sections("sección6").Controls("TxtMateria").DataField = "materiaexpediente"

  RepEscrito.Sections("sección6").Controls("TxtRegion").DataField = "region"
  RepEscrito.Sections("sección6").Controls("TxtProvincia").DataField = "provincia"
  RepEscrito.Sections("sección6").Controls("TxtDistrito").DataField = "distrito"

  RepEscrito.Sections("sección6").Controls("TxtEscritoNumero").DataField = "escritonumero"
  RepEscrito.Sections("sección6").Controls("TxtEscritoLetra").DataField = "escritoletra"
  RepEscrito.Sections("sección6").Controls("TxtMateriaEscrito").DataField = "materiaescrito"
  RepEscrito.Sections("sección6").Controls("TxtTipo").DataField = "tipo"
  RepEscrito.Sections("sección6").Controls("TxtNumero").DataField = "numero"
  RepEscrito.Sections("sección6").Controls("TxtRecurrente").DataField = "recurrente"
  RepEscrito.Sections("sección6").Controls("TxtLE").DataField = "le"
  RepEscrito.Sections("sección6").Controls("TxtCargo").DataField = "cargo"
  RepEscrito.Sections("sección6").Controls("TxtDireccion").DataField = "direccion"
  RepEscrito.Sections("sección6").Controls("TxtAsunto").DataField = "asunto"
  RepEscrito.Sections("sección6").Controls("TxtFolios").DataField = "folios"

  RepEscrito.Sections("sección6").Controls("TxtObservacion").DataField = "observacion"

  RepEscrito.Sections("sección6").Controls("TxtResponsable").DataField = "Responsable"
  RepEscrito.Sections("sección6").Controls("TxtFechaRecepcion").DataField = "FechaRecepcion"
  RepEscrito.Sections("sección6").Controls("TxtFechaIngreso").DataField = "Fechaingreso"
  RepEscrito.Sections("sección6").Controls("TxtArea").DataField = "area"

  RepEscrito.Sections("sección6").Controls("TxtEstado").DataField = "Estado"

  RepEscrito.Sections("sección8").Controls("TxtFechaEnvio").DataMember = "ENVIO"
  RepEscrito.Sections("sección8").Controls("TxtFechaEnvio").DataField = "fechaenvio"
  RepEscrito.Sections("sección8").Controls("TxtResponsableEnvio").DataMember = "ENVIO"
  RepEscrito.Sections("sección8").Controls("TxtResponsableEnvio").DataField = "responsableenvio"
  RepEscrito.Sections("sección8").Controls("TxtEstadoEnvio").DataMember = "ENVIO"
  RepEscrito.Sections("sección8").Controls("TxtEstadoEnvio").DataField = "estado"

  RepEscrito.Sections("sección1").Controls("TxtFechaRecepcionRecepcion").DataMember = "RECEPCION"
  RepEscrito.Sections("sección1").Controls("TxtFechaRecepcionRecepcion").DataField = "fecharecepcion"
  RepEscrito.Sections("sección1").Controls("TxtResponsableRecepcion").DataMember = "RECEPCION"
  RepEscrito.Sections("sección1").Controls("TxtResponsableRecepcion").DataField = "responsablerecepcion"

  On Error Resume Next
     Call BasImprimir.VerReporte(RepEscrito, "")
  On Error GoTo 0




End Sub
Public Sub PHistoriaExpediente(sCodigo As Double)
  Dim sSqlExpediente As String, sSqlEnvio As String, sSqlRecepcion As String, sSqlEscrito As String
  If RShape.State = adStateOpen Then RShape.Close

  sSqlExpediente = "SELECT Expediente.codigo AS idexpediente, Expediente.fechaingreso AS fechaingreso, " & _
  "CASE WHEN Expediente.expediente <> 0 THEN REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + ' - ' + Expediente.año " & _
  "ELSE Expediente.procedencia END AS Expediente, TipoMateria.nombre AS MateriaExpediente,  " & _
  "Region.nombre as Region, Provincia.nombre as Provincia, Distrito.nombre as Distrito, " & _
  "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
  "Expediente.Recepcion AS fecharecepcion, " & _
  "CASE WHEN Expediente.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado, " & _
  "TipoArea.nombre AS area  " & _
  "FROM Expediente LEFT JOIN Region ON Expediente.idregion = Region.codigo " & _
  "LEFT JOIN Provincia ON Expediente.idprovincia = Provincia.codigo " & _
  "LEFT JOIN Distrito ON Expediente.iddistrito = Distrito.codigo " & _
  "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
  "LEFT JOIN TipoArea ON Expediente.idarea = TipoArea.codigo " & _
  "LEFT JOIN Personal ON Expediente.idtiene = Personal.codigo " & _
  "LEFT JOIN Estado ON Expediente.idestado = Estado.codigo " & _
  "WHERE Expediente.codigo = '?' "
  sSqlExpediente = SQLParams(sSqlExpediente, sCodigo)

  sSqlEnvio = "SELECT MovimientoExpediente.idexpediente AS idexpediente, MovimientoExpediente.codigo AS idmovimiento, " & _
  "MovimientoExpediente.fechaenvio AS fechaenvio, " & _
  "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsableenvio, " & _
  "TipoArea.nombre AS arearesponsable, " & _
  "CASE WHEN MovimientoExpediente.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado " & _
  "FROM MovimientoExpediente " & _
  "LEFT JOIN Personal ON MovimientoExpediente.idenvio = Personal.codigo " & _
  "LEFT JOIN TipoArea ON Personal.idarea = TipoArea.codigo " & _
  "LEFT JOIN Estado ON MovimientoExpediente.idestado = Estado.codigo " & _
  "ORDER BY MovimientoExpediente.codigo "

  sSqlRecepcion = "SELECT MovimientoExpediente.idexpediente AS idexpediente, MovimientoExpediente.codigo AS idmovimiento, " & _
  "MovimientoExpediente.fecharecepcion AS fecharecepcion, " & _
  "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsablerecepcion, " & _
  "TipoArea.nombre AS arearesponsable, " & _
  "CASE WHEN MovimientoExpediente.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado " & _
  "FROM MovimientoExpediente " & _
  "LEFT JOIN Personal ON MovimientoExpediente.idrecepciona = Personal.codigo " & _
  "LEFT JOIN TipoArea ON Personal.idarea = TipoArea.codigo " & _
  "LEFT JOIN Estado ON MovimientoExpediente.idestado = Estado.codigo " & _
  "ORDER BY MovimientoExpediente.codigo "

  'sSqlEscrito = "SELECT Expediente.codigo AS idexpediente, Documento.codigo AS idescrito, " & _
  "REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) AS escritonumero, " & _
  "Documento.escritoletra AS escritoletra, TipoMateria.nombre AS MateriaEscrito,  " & _
  "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
  "TipoArea.nombre AS area  " & _
  "FROM Documento LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
  "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
  "LEFT JOIN TipoArea ON Expediente.idarea = TipoArea.codigo " & _
  "LEFT JOIN Personal ON Expediente.idtiene = Personal.codigo " & _
  "WHERE Expediente.codigo = '?' "
  'sSqlExpediente = SQLParams(sSqlExpediente, sCodigo)

  sSql = "SHAPE {" & sSqlExpediente & "} AS DOCUMENTO " & _
  "APPEND (( SHAPE {" & sSqlEnvio & "} AS ENVIO " & _
  "APPEND ({ " & sSqlRecepcion & "} AS RECEPCION " & _
  "RELATE idmovimiento TO idmovimiento)) " & _
  "RELATE idexpediente TO idexpediente) "

  RShape.Source = SQLParams(sSql, sCodigo)
  RShape.Open

  Set RepExpedienteMovimiento.DataSource = RShape

  RepExpedienteMovimiento.Sections("sección6").Controls("TxtExpediente").DataField = "Expediente"
  RepExpedienteMovimiento.Sections("sección6").Controls("TxtMateria").DataField = "materiaexpediente"

  RepExpedienteMovimiento.Sections("sección6").Controls("TxtRegion").DataField = "region"
  RepExpedienteMovimiento.Sections("sección6").Controls("TxtProvincia").DataField = "provincia"
  RepExpedienteMovimiento.Sections("sección6").Controls("TxtDistrito").DataField = "distrito"

  RepExpedienteMovimiento.Sections("sección6").Controls("TxtResponsablePrincipal").DataField = "Responsable"
  RepExpedienteMovimiento.Sections("seccióN6").Controls("TxtFechaRecepcionPrincipal").DataField = "FechaRecepcion"
  RepExpedienteMovimiento.Sections("sección6").Controls("TxtFechaIngresoPrincipal").DataField = "Fechaingreso"
  RepExpedienteMovimiento.Sections("sección6").Controls("TxtAreaPrincipal").DataField = "area"

  RepExpedienteMovimiento.Sections("sección6").Controls("TxtEstadoActual").DataField = "Estado"

  RepExpedienteMovimiento.Sections("sección8").Controls("TxtFechaEnvio").DataMember = "ENVIO"
  RepExpedienteMovimiento.Sections("sección8").Controls("TxtFechaEnvio").DataField = "fechaenvio"
  RepExpedienteMovimiento.Sections("sección8").Controls("TxtResponsableEnvio").DataMember = "ENVIO"
  RepExpedienteMovimiento.Sections("sección8").Controls("TxtResponsableEnvio").DataField = "responsableenvio"
  RepExpedienteMovimiento.Sections("sección8").Controls("TxtEstadoEnvio").DataMember = "ENVIO"
  RepExpedienteMovimiento.Sections("sección8").Controls("TxtEstadoEnvio").DataField = "estado"

  RepExpedienteMovimiento.Sections("sección1").Controls("TxtFechaRecepcion").DataMember = "RECEPCION"
  RepExpedienteMovimiento.Sections("sección1").Controls("TxtFechaRecepcion").DataField = "fecharecepcion"
  RepExpedienteMovimiento.Sections("sección1").Controls("TxtResponsableRecepcion").DataMember = "RECEPCION"
  RepExpedienteMovimiento.Sections("sección1").Controls("TxtResponsableRecepcion").DataField = "responsablerecepcion"
  RepExpedienteMovimiento.Sections("sección1").Controls("TxtEstadoRecepcion").DataMember = "Recepcion"
  RepExpedienteMovimiento.Sections("sección1").Controls("TxtEstadoRecepcion").DataField = "estado"

  On Error Resume Next
     Call BasImprimir.VerReporte(RepExpedienteMovimiento, "")
  On Error GoTo 0

End Sub

Public Sub PExcelRosa(sCriterio As String)

   Dim ObjExcel As Excel.Application


  sSql = "SELECT COUNT(Documento.codigo) AS total FROM Documento WHERE ? "
  PConsulta 0, SQLParams(sSql, sCriterio)
  If RsC.RecordCount <> 0 Then
     If RsC!total = 0 Then
        Exit Sub

     End If

  End If
  RsC.Close

  Set ObjExcel = New Excel.Application
  ObjExcel.Visible = True
  'ObjExcel.SheetsInNewWorkbook = 1
  ObjExcel.Workbooks.Add

 sSql = "SELECT CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.detalle + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año    " & _
 "ELSE TipoExpediente.nombre END AS Expediente, Procedencia.nombre AS procedencia, Documento.fechaingreso AS fechaingreso, " & _
 "Ubigeo.region AS region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito, " & _
 "Documento.recurrente AS recurrente, Documento.cargo AS cargo, Documento.le AS le,  " & _
 "Documento.Asunto AS asunto, Documento.observacion, " & _
 "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) " & _
 "+ CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
 "Expediente.informe AS informe, Expediente.acuerdo AS acuerdo, Expediente.observacion AS observacion, " & _
 "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsableescrito, " & _
 "Estado.nombre AS estado " & _
 "FROM Documento LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
 "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
 "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
 "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
 "LEFT JOIN Ubigeo ON Expediente.Ubigeo = Ubigeo.ubigeo " & _
 "LEFT JOIN Procedencia ON Expediente.idprocedencia = Procedencia.codigo " & _
 "LEFT JOIN Personal ON Expediente.idresponsable = Personal.codigo " & _
 "LEFT JOIN Estado ON Expediente.idestado = Estado.codigo " & _
 "WHERE ? ORDER BY Documento.escritonumero DESC, Documento.escritoletra "
 PConsulta 0, SQLParams(sSql, sCriterio)





 ObjExcel.Sheets(1).Cells(12, 1) = "EXPEDIENTE"
 ObjExcel.Sheets(1).Cells(12, 1).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 1).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 1).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 1).ColumnWidth = 14

 ObjExcel.Sheets(1).Cells(12, 2) = "FECHA INGRESO"
 ObjExcel.Sheets(1).Cells(12, 2).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 2).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 2).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 3).ColumnWidth = 15

 ObjExcel.Sheets(1).Cells(12, 3) = "PROVINCIA"
 ObjExcel.Sheets(1).Cells(12, 3).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 3).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 3).Interior.ColorIndex = 15


 ObjExcel.Sheets(1).Cells(12, 4) = "DISTRITO"
 ObjExcel.Sheets(1).Cells(12, 4).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 4).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 4).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 4).ColumnWidth = 30

 ObjExcel.Sheets(1).Cells(12, 5) = "RECURRENTE"
 ObjExcel.Sheets(1).Cells(12, 5).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 5).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 5).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 5).ColumnWidth = 55

 ObjExcel.Sheets(1).Cells(12, 6) = "ASUNTO"
 ObjExcel.Sheets(1).Cells(12, 6).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 6).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 6).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 6).ColumnWidth = 55

 ObjExcel.Sheets(1).Cells(12, 7) = "ESCRITO/ASESOR"
 ObjExcel.Sheets(1).Cells(12, 7).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 7).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 7).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 7).ColumnWidth = 55

 ObjExcel.Sheets(1).Cells(12, 8) = "INFORME"
 ObjExcel.Sheets(1).Cells(12, 8).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 8).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 8).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 8).ColumnWidth = 55

 ObjExcel.Sheets(1).Cells(12, 9) = "RESOLUCION"
 ObjExcel.Sheets(1).Cells(12, 9).Font.Bold = True
 ObjExcel.Sheets(1).Cells(12, 9).Borders.LineStyle = 1
 ObjExcel.Sheets(1).Cells(12, 9).Interior.ColorIndex = 15
 ObjExcel.Sheets(1).Cells(12, 9).ColumnWidth = 55


  If RsC.RecordCount <> 0 Then
   RsC.MoveFirst
     For I = 13 To RsC.RecordCount + 13 - 1

     ObjExcel.Sheets(1).Cells(I, 1) = "" & RsC!Expediente
     ObjExcel.Sheets(1).Cells(I, 1).Borders.LineStyle = 1

     ObjExcel.Sheets(1).Cells(I, 2) = "" & Format(RsC!FechaIngreso, "dd/mm/yyyy")
     ObjExcel.Sheets(1).Cells(I, 2).Borders.LineStyle = 1

     ObjExcel.Sheets(1).Cells(I, 3) = "" & RsC!Provincia
     ObjExcel.Sheets(1).Cells(I, 3).Borders.LineStyle = 1

     ObjExcel.Sheets(1).Cells(I, 4) = "" & RsC!Distrito
     ObjExcel.Sheets(1).Cells(I, 4).Borders.LineStyle = 1

     ObjExcel.Sheets(1).Cells(I, 5) = "" & RsC!Recurrente & " " & RsC!Cargo
     ObjExcel.Sheets(1).Cells(I, 5).Borders.LineStyle = 1
     ObjExcel.Sheets(1).Cells(I, 5).WrapText = True

     ObjExcel.Sheets(1).Cells(I, 6) = "" & RsC!Asunto
     ObjExcel.Sheets(1).Cells(I, 6).Borders.LineStyle = 1
     ObjExcel.Sheets(1).Cells(I, 6).WrapText = True

     ObjExcel.Sheets(1).Cells(I, 7) = "" & RsC!Escrito
     ObjExcel.Sheets(1).Cells(I, 7).Borders.LineStyle = 1
     ObjExcel.Sheets(1).Cells(I, 7).WrapText = True

     ObjExcel.Sheets(1).Cells(I, 8) = "" & RsC!INFORME
     ObjExcel.Sheets(1).Cells(I, 8).Borders.LineStyle = 1
     ObjExcel.Sheets(1).Cells(I, 8).WrapText = True

     ObjExcel.Sheets(1).Cells(I, 9) = "" & RsC!ACUERDO
     ObjExcel.Sheets(1).Cells(I, 9).Borders.LineStyle = 1
     ObjExcel.Sheets(1).Cells(I, 9).WrapText = True

     RsC.MoveNext
     Next I
  End If


End Sub

Public Sub PHistoriaEscrito(sForm As Object, sCodigo As Double)

   sSql = "SELECT Movimiento.fechaenvio AS fechaenvio, T1.abreviatura AS areaenvio, " & _
   "P1.nombre + ' ' + P1.apellidop + ' ' + P1.apellidom AS responsableenvio, " & _
   "CASE WHEN Movimiento.idestado < = 0 THEN 'NUEVO' ELSE Estado.nombre END AS Estado, " & _
   "Movimiento.fecharecepcion AS fecharecepcion, T2.abreviatura AS arearecepciona, " & _
   "P2.nombre + ' ' + P2.apellidop + ' ' + P2.apellidom AS responsablerecepcion, Movimiento.nota AS nota " & _
   "FROM Movimiento " & _
   "LEFT JOIN Personal AS P1 ON Movimiento.idenvio = P1.codigo " & _
   "LEFT JOIN Area AS T1 ON Movimiento.idareaenvio = T1.codigo " & _
   "LEFT JOIN Personal AS P2 ON Movimiento.idrecepciona = P2.codigo " & _
   "LEFT JOIN Area AS T2 ON Movimiento.idarearecepciona = T2.codigo " & _
   "LEFT JOIN Estado ON Movimiento.idestado = Estado.codigo " & _
   "WHERE Movimiento.iddocumento = '?' ORDER BY Movimiento.codigo "

   PConsulta 2, SQLParams(sSql, sCodigo)

   Set sForm.DataGrid1.DataSource = Rs2
   sForm.DataGrid1.Columns(0).Width = 1700
   sForm.DataGrid1.Columns(0).Caption = "Fecha Envio"
   sForm.DataGrid1.Columns(1).Width = 500
   sForm.DataGrid1.Columns(1).Caption = "Area"
   sForm.DataGrid1.Columns(2).Width = 2200
   sForm.DataGrid1.Columns(2).Caption = "Responsable Envio"
   sForm.DataGrid1.Columns(3).Width = 1000
   sForm.DataGrid1.Columns(3).Caption = "Estado"
   sForm.DataGrid1.Columns(4).Width = 1700
   sForm.DataGrid1.Columns(4).Caption = "Fecha Recepción"
   sForm.DataGrid1.Columns(5).Width = 500
   sForm.DataGrid1.Columns(5).Caption = "Area"
   sForm.DataGrid1.Columns(6).Width = 2200
   sForm.DataGrid1.Columns(6).Caption = "Responsable Recepción"
   sForm.DataGrid1.Columns(7).Width = 5000
   sForm.DataGrid1.Columns(7).Caption = "Nota"


End Sub
