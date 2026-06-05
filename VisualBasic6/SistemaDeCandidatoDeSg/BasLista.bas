Attribute VB_Name = "BasConsultaLista"
Option Explicit
Dim LoExcel As Object
Dim Libro As Object
Dim SqlLista As String, SqlOrganizacion As String, SqlCandidato As String

Public Sub PConResumenListaRegion(sBusca As String, sDetalle As String)

  sSql = "SELECT Lista.codigo AS codigo, ' ' + Ubigeo.region AS region, ' ' + Ubigeo.Provincia AS provincia, " & _
  "' ' + Ubigeo.distrito AS distrito, " & _
  "CASE WHEN Lista.idtipo = '1' THEN 'REGIONAL' END AS Regional, " & _
  "CASE WHEN Lista.idtipo = '2' THEN 'PROVINCIAL' END AS Provincial, " & _
  "CASE WHEN Lista.idtipo = '3' THEN 'DISTRITAL' END AS Distrital, " & _
  "CASE WHEN Organizacion.idtipo = '1' THEN Organizacion.idtipo END AS ONacional, " & _
  "CASE WHEN Organizacion.idtipo = '2' THEN Organizacion.idtipo END AS ORegional, " & _
  "CASE WHEN Organizacion.idtipo = '3' OR Organizacion.idtipo = '4' THEN Organizacion.idtipo END AS OLocal " & _
  "FROM lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
  "LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
  "WHERE Lista.codigo <> 0  AND Lista.estado <> '2' ? ORDER BY Ubigeo.region "
  sSql = SQLParams(sSql, sBusca)

  sSql = " SHAPE {" & sSql & "} AS LISTA " & _
  "COMPUTE LISTA, COUNT(LISTA.regional) AS regional, COUNT(LISTA.provincial) AS provincial, " & _
  "COUNT(LISTA.distrital) AS distrital, " & _
  "COUNT(LISTA.onacional) AS onacional, COUNT(LISTA.oregional) AS oregional, " & _
  "COUNT(LISTA.olocal) AS olocal, " & _
  "COUNT(LISTA.codigo) AS total BY  'Region'"
  
  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = sSql
  RShape.Open
  
  Set RepResumenListaRegion.DataSource = RShape

  RepResumenListaRegion.Sections("sección6").Controls("TxtRegion").DataField = "region"
  RepResumenListaRegion.Sections("sección6").Controls("TxtRegional").DataField = "Regional"
  RepResumenListaRegion.Sections("sección6").Controls("TxtProvincial").DataField = "Provincial"
  RepResumenListaRegion.Sections("sección6").Controls("TxtDistrital").DataField = "Distrital"
  
  RepResumenListaRegion.Sections("sección6").Controls("TxtONacional").DataField = "onacional"
  RepResumenListaRegion.Sections("sección6").Controls("TxtORegional").DataField = "oregional"
  RepResumenListaRegion.Sections("sección6").Controls("TxtOLocal").DataField = "olocal"
  
  RepResumenListaRegion.Sections("sección1").Controls("TxtA1").DataMember = "LISTA"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA1").DataField = "region"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA2").DataMember = "LISTA"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA2").DataField = "Regional"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA3").DataMember = "LISTA"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA3").DataField = "Provincial"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA4").DataMember = "LISTA"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA4").DataField = "Distrital"
  
  RepResumenListaRegion.Sections("sección1").Controls("TxtA5").DataMember = "LISTA"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA5").DataField = "onacional"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA6").DataMember = "LISTA"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA6").DataField = "oregional"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA7").DataMember = "LISTA"
  RepResumenListaRegion.Sections("sección1").Controls("TxtA7").DataField = "olocal"
  
  RepResumenListaRegion.Sections("sección5").Controls("Fun1").DataField = "regional"
  RepResumenListaRegion.Sections("sección5").Controls("Fun2").DataField = "provincial"
  RepResumenListaRegion.Sections("sección5").Controls("Fun3").DataField = "distrital"
  RepResumenListaRegion.Sections("sección5").Controls("FunTotal").DataField = "total"

  RepResumenListaRegion.Sections("sección1").Visible = False
 
  On Error Resume Next
  Call BasDatos.VerReporte(RepResumenListaRegion, sDetalle)
  On Error GoTo 0

End Sub
Public Sub PConResumenListaProvincia(sBusca As String, sDetalle As String)

  sSql = "SELECT ' ' + Ubigeo.region AS region, ' ' + Ubigeo.provincia AS provincia, " & _
  "CASE WHEN Lista.idtipo = '2' THEN COUNT(LISTA.idtipo) END AS Provincial " & _
  "FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
  "WHERE Lista.idtipo = '2' AND Lista.estado <> '2' ? " & _
  "GROUP BY Ubigeo.region, Ubigeo.provincia, Lista.idtipo ORDER BY Ubigeo.region "

  
  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = SQLParams(sSql, sBusca)
  RShape.Open
  
  Set RepResumenListaProvincia.DataSource = RShape

  RepResumenListaProvincia.Sections("sección1").Controls("TxtRegion").DataField = "region"
  RepResumenListaProvincia.Sections("sección1").Controls("TxtProvincia").DataField = "provincia"
  RepResumenListaProvincia.Sections("sección1").Controls("TxtProvincial").DataField = "Provincial"


  RepResumenListaProvincia.Sections("sección5").Controls("Fun1").DataField = "provincial"


 
  On Error Resume Next
  Call BasDatos.VerReporte(RepResumenListaProvincia, sDetalle)
  On Error GoTo 0

End Sub

Public Sub PConResumenListaDistrito(sBusca As String, sDetalle As String)

  sSql = "SELECT ' ' + Ubigeo.region AS region, ' ' + Ubigeo.provincia AS provincia, ' ' + Ubigeo.distrito AS distrito, " & _
  "CASE WHEN Lista.idtipo = '3' THEN COUNT(LISTA.idtipo) END As Distrital " & _
  "FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
  "WHERE Lista.idtipo = '3' AND Lista.estado <> '2' ? " & _
  "GROUP BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito, Lista.idtipo " & _
  "ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito "
  sSql = SQLParams(sSql, sBusca)

  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = sSql
  RShape.Open
  
  Set RepResumenListaDistrito.DataSource = RShape

  RepResumenListaDistrito.Sections("sección1").Controls("TxtRegion").DataField = "region"
  RepResumenListaDistrito.Sections("sección1").Controls("TxtProvincia").DataField = "provincia"
  RepResumenListaDistrito.Sections("sección1").Controls("TxtDistrito").DataField = "distrito"
  RepResumenListaDistrito.Sections("sección1").Controls("TxtDistrital").DataField = "distrital"
  
  RepResumenListaDistrito.Sections("sección5").Controls("Fun1").DataField = "distrital"
 
  On Error Resume Next
  Call BasDatos.VerReporte(RepResumenListaDistrito, sDetalle)
  On Error GoTo 0

End Sub

Public Sub PUbicacion(sBuscaLista As String, sBuscaCandidato As String, sDetalle As String, _
Optional sDetallado As Boolean = True)

   SqlOrganizacion = " SELECT Lista.codigo AS idlista, " & _
   "CASE WHEN Lista.idtipo = 1 THEN 'Regional' WHEN Lista.idtipo = 2 THEN 'Provincial' " & _
   "WHEN Lista.idtipo = 3 THEN 'Distrital' END AS lista, " & _
   "Ubigeo.distrito AS distrito, Ubigeo.provincia AS provincia, Ubigeo.region AS region, " & _
   "TipoOrganizacion.nombre AS tipoo, Organizacion.denominacion AS denominacion, " & _
   "CASE WHEN Lista.inscripcion = '1'  AND Lista.numero <> '0' THEN 'Resolución Definitiva N° ' +  REPLICATE('0', 5 - LEN(Lista.numero)) + Lista.numero + ' - ' + " & _
   "CONVERT (char(8), lista.fecha,3) + ' - JEE ' + Jurados.nombre " & _
   "WHEN Lista.inscripcion = '0'  AND Lista.numero <> '0' THEN 'Resolución Provisional N° ' +  REPLICATE('0', 5 - LEN(Lista.numero)) + Lista.numero + ' - ' + " & _
   "CONVERT ( char(8), lista.fecha,3) + ' - JEE ' + Jurados.nombre END as jee " & _
   "FROM Lista LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
   "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
   "LEFT JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
   "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
   "WHERE Lista.codigo <> 0  AND Lista.estado <> '2' ? ORDER BY Ubigeo.region, Ubigeo.provincia, " & _
   "Ubigeo.distrito, Organizacion.denominacion "
   SqlOrganizacion = SQLParams(SqlOrganizacion, sBuscaLista)
   
'   If sCandidato = 0 Then
      SqlCandidato = " SELECT Candidato.idlista AS idlista, ' ' + TipoCandidato.nombre as tipo, " & _
      "CASE WHEN Candidato.idtipo = '6' THEN Candidato.numero END AS numero, " & _
      "CASE WHEN Clase.le = '1' THEN ' ' + Candidato.apellidop + ' ' + Candidato.apellidom + ', ' " & _
      "+ Candidato.nombre END as nombre, " & _
      "CASE WHEN Clase.le = '1' THEN ' LE/DNI ' + Candidato.le " & _
      "WHEN Clase.le = '0' THEN ' LE/DNI (' + Clase.nombre + ') ' + Candidato.le END AS le " & _
      "FROM Candidato " & _
      "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
      "LEFT JOIN TipoCandidato ON Candidato.idtipo = TipoCandidato.codigo " & _
      "WHERE Candidato.codigo <> 0 ? ORDER BY TipoCandidato.codigo, Candidato.numero "
      SqlCandidato = SQLParams(SqlCandidato, sBuscaCandidato)
      
'     ElseIf sCandidato = 1 Then
'      SqlCandidato = " SELECT Candidato.idlista AS idlista, " & _
'      "CASE WHEN Candidato.idtipo = '6' THEN Candidato.numero END AS numero, " & _
'      "CASE WHEN Clase.le = '0' THEN ' (' + Clase.nombre + ') ' + TipoCandidato.nombre " & _
'      "ELSE ' ' + TipoCandidato.nombre END AS tipo, " & _
'      "' ' + Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS nombre, " & _
'      "' LE/DNI ' + Candidato.le AS le " & _
'      "FROM Candidato " & _
'      "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
'      "LEFT JOIN TipoCandidato ON candidato.idtipo = TipoCandidato.codigo " & _
'      "WHERE Candidato.codigo <> 0 ? ORDER BY TipoCandidato.codigo, Candidato.numero "
'      SqlCandidato = SQLParams(SqlCandidato, sBuscaCandidato)
'     ElseIf sCandidato = 2 Then
'      SqlCandidato = " SELECT Candidato.idlista AS idlista, " & _
'      "CASE WHEN Candidato.idtipo = '6' THEN Candidato.numero END AS numero, " & _
'      "CASE WHEN Clase.le = '0' THEN ' (' + Clase.nombre + ') ' + TipoCandidato.nombre " & _
'      "ELSE ' ' + TipoCandidato.nombre END AS tipo, " & _
'      "' ' + Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS nombre, " & _
'      "' LE/DNI ' + Candidato.le AS le " & _
'      "FROM Candidato " & _
'      "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
'      "LEFT JOIN TipoCandidato ON candidato.idtipo = TipoCandidato.codigo " & _
'      "WHERE Candidato.codigo <> 0 AND CLase.le = '6' ? ORDER BY TipoCandidato.codigo, Candidato.numero "
'      SqlCandidato = SQLParams(SqlCandidato, sBuscaCandidato)
'   End If
  
   sSql = "SHAPE (SHAPE ( SHAPE ( SHAPE {" & SqlOrganizacion & "}  AS LISTA " & _
   "APPEND ({" & SqlCandidato & "} AS CANDIDATO " & _
   "RELATE idlista TO idlista )) " & _
   "COMPUTE LISTA BY  'distrito', 'provincia', 'region') AS DISTRITO " & _
   "COMPUTE DISTRITO BY 'provincia', 'region') AS PROVINCIA " & _
   "COMPUTE PROVINCIA BY 'region'"

   If RShape.State = adStateOpen Then RShape.Close
   RShape.Source = sSql
   RShape.Open
  
   Set RepListaUbicacion.DataSource = RShape

   RepListaUbicacion.Sections("sección6").Controls("TxtRegionA").DataField = "region"
    
   RepListaUbicacion.Sections("sección8").Controls("TxtProvinciaB").DataMember = "PROVINCIA"
   RepListaUbicacion.Sections("sección8").Controls("TxtProvinciaB").DataField = "provincia"
    
   RepListaUbicacion.Sections("sección10").Controls("TxtDistritoC").DataMember = "DISTRITO"
   RepListaUbicacion.Sections("sección10").Controls("TxtDistritoC").DataField = "distrito"
          
   RepListaUbicacion.Sections("sección12").Controls("TxtJEED").DataMember = "LISTA"
   RepListaUbicacion.Sections("sección12").Controls("TxtJEED").DataField = "jee"
  
   RepListaUbicacion.Sections("sección12").Controls("TxtTipoD").DataMember = "LISTA"
   RepListaUbicacion.Sections("sección12").Controls("TxtTipoD").DataField = "tipoo"
            
   RepListaUbicacion.Sections("sección12").Controls("TxtDenominacionD").DataMember = "LISTA"
   RepListaUbicacion.Sections("Sección12").Controls("TxtDenominacionD").DataField = "denominacion"
  
   RepListaUbicacion.Sections("sección12").Controls("TxtListaD").DataMember = "LISTA"
   RepListaUbicacion.Sections("Sección12").Controls("TxtListaD").DataField = "lista"
  
   RepListaUbicacion.Sections("sección1").Controls("TxtNumeroE").DataMember = "CANDIDATO"
   RepListaUbicacion.Sections("sección1").Controls("TxtNumeroE").DataField = "numero"
  
   RepListaUbicacion.Sections("sección1").Controls("TxtTipoE").DataMember = "CANDIDATO"
   RepListaUbicacion.Sections("sección1").Controls("TxtTipoE").DataField = "tipo"

   RepListaUbicacion.Sections("sección1").Controls("TxtNombreE").DataMember = "CANDIDATO"
   RepListaUbicacion.Sections("sección1").Controls("TxtNombreE").DataField = "nombre"
  
   RepListaUbicacion.Sections("sección1").Controls("TxtLEE").DataMember = "CANDIDATO"
   RepListaUbicacion.Sections("sección1").Controls("TxtLEE").DataField = "le"
  
  If sDetallado = False Then
     RepListaUbicacion.Sections("sección1").Visible = False
  End If
  
  On Error Resume Next
  Call BasDatos.VerReporte(RepListaUbicacion, sDetalle)
  On Error GoTo 0
  
  
End Sub
Public Sub PConResumenListaJurado(sBusca As String, sDetalle As String)
  sSql = "SELECT Lista.codigo AS codigo, ' ' + Ubigeo.region AS region, Jurados.nombre AS jurado, " & _
  "CASE WHEN Lista.idtipo = '1' THEN 'REGIONAL' END AS regional, " & _
  "CASE WHEN Lista.idtipo = '2' THEN 'PROVINCIAL' END AS provincial, " & _
  "CASE WHEN Lista.idtipo = '3' THEN 'DISTRITAL' END AS distrital " & _
  "FROM Lista LEFT OUTER JOIN Ubigeo ON Lista.Ubigeo = Ubigeo.ubigeo " & _
  "LEFT OUTER JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
  "WHERE (Lista.CODIGO <> 0) AND Lista.estado <> '2' AND  (Not (Lista.IDJURADO IS NULL)) ? " & _
  "ORDER BY Ubigeo.region, Jurados.nombre"
  sSql = SQLParams(sSql, sBusca)
  
  
  sSql = " SHAPE {" & sSql & "} AS LISTA " & _
  "COMPUTE LISTA, COUNT(LISTA.regional) AS regional, COUNT(LISTA.provincial) AS provincial, " & _
  "COUNT(LISTA.distrital) AS distrital, COUNT(LISTA.jurado) AS total BY  'region', 'Jurado' "
  
  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = sSql
  RShape.Open
  
  Set RepResumenListaJurado.DataSource = RShape

  RepResumenListaJurado.Sections("sección6").Controls("TxtRegionA").DataField = "region"
  RepResumenListaJurado.Sections("sección6").Controls("TxtJuradoA").DataField = "jurado"
  RepResumenListaJurado.Sections("sección6").Controls("TxtRegionalA").DataField = "regional"
  RepResumenListaJurado.Sections("sección6").Controls("TxtProvincialA").DataField = "provincial"
  RepResumenListaJurado.Sections("sección6").Controls("TxtDistritalA").DataField = "distrital"
  RepResumenListaJurado.Sections("sección6").Controls("TxtTotalA").DataField = "total"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtRegionB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtRegionB").DataField = "region"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtJuradoB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtJuradoB").DataField = "jurado"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtRegionalB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtRegionalB").DataField = "regional"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtProvincialB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtProvincialB").DataField = "provincial"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtDistritalB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtDistritalB").DataField = "distrital"
  
  RepResumenListaJurado.Sections("sección5").Controls("FunRegional").DataField = "regional"
  RepResumenListaJurado.Sections("sección5").Controls("FunProvincial").DataField = "provincial"
  RepResumenListaJurado.Sections("sección5").Controls("FunDistrital").DataField = "distrital"
  RepResumenListaJurado.Sections("sección5").Controls("FunTotal").DataField = "total"

 
 
 
  On Error Resume Next
     Call BasDatos.VerReporte(RepResumenListaJurado, sDetalle)
  On Error GoTo 0

End Sub


Public Sub PExcel()
'Dim Objexcel As excel.Application

'Set Objexcel = New excel.Application
'Objexcel.Visible = True
'Objexcel.SheetsInNewWorkbook = 1
'Objexcel.Workbooks.Add

  sSql = "SELECT Lista.codigo AS codigo, ' ' + Region.nombre AS region, Jurados.nombre AS jurado, " & _
  "CASE WHEN Lista.tipo = 'Regional' THEN 'Regional' END AS regional, " & _
  "CASE WHEN Lista.tipo = 'Provincial' THEN 'Provincial' END AS provincial, " & _
  "CASE WHEN Lista.tipo = 'Distrital' THEN 'Distrital' END AS distrital " & _
  "FROM Lista LEFT OUTER JOIN Region ON Lista.idregion = Region.codigo " & _
  "LEFT OUTER JOIN Jurados ON Lista.idjurado = Jurados.codigo " & _
  "WHERE (Lista.CODIGO <> 0) And (Not (Lista.IDJURADO Is Null)) ? " & _
  "ORDER BY dbo.Region.nombre, dbo.Jurados.nombre"
    
  sSql = " SHAPE {" & sSql & "} AS LISTA " & _
  "COMPUTE LISTA, COUNT(LISTA.regional) AS regional, COUNT(LISTA.provincial) AS provincial, " & _
  "COUNT(LISTA.distrital) AS distrital, COUNT(LISTA.jurado) AS total BY  'region', 'Jurado' "
  
  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = sSql
  RShape.Open
  
  Set RepResumenListaJurado.DataSource = RShape

  RepResumenListaJurado.Sections("sección6").Controls("TxtRegionA").DataField = "region"
  RepResumenListaJurado.Sections("sección6").Controls("TxtJuradoA").DataField = "jurado"
  RepResumenListaJurado.Sections("sección6").Controls("TxtRegionalA").DataField = "regional"
  RepResumenListaJurado.Sections("sección6").Controls("TxtProvincialA").DataField = "provincial"
  RepResumenListaJurado.Sections("sección6").Controls("TxtDistritalA").DataField = "distrital"
  RepResumenListaJurado.Sections("sección6").Controls("TxtTotalA").DataField = "total"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtRegionB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtRegionB").DataField = "region"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtJuradoB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtJuradoB").DataField = "jurado"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtRegionalB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtRegionalB").DataField = "regional"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtProvincialB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtProvincialB").DataField = "provincial"
  
  RepResumenListaJurado.Sections("sección1").Controls("TxtDistritalB").DataMember = "LISTA"
  RepResumenListaJurado.Sections("sección1").Controls("TxtDistritalB").DataField = "distrital"
  
  RepResumenListaJurado.Sections("sección5").Controls("FunRegional").DataField = "regional"
  RepResumenListaJurado.Sections("sección5").Controls("FunProvincial").DataField = "provincial"
  RepResumenListaJurado.Sections("sección5").Controls("FunDistrital").DataField = "distrital"
  RepResumenListaJurado.Sections("sección5").Controls("FunTotal").DataField = "total"

 
 
 
  On Error Resume Next
     Call BasDatos.VerReporte(RepResumenListaJurado, "sDetalle")
  On Error GoTo 0

End Sub


Public Sub PUbicacionExcel(sBusca As String, Optional sDetalle As Boolean = True)

   If sDetalle = True Then
   
      SqlCandidato = "SELECT Ubigeo.region AS REGIÓN, Ubigeo.provincia AS PROVINCIA, Ubigeo.distrito AS DISTRITO, " & _
      "Organizacion.denominacion AS [ORGANIZACIÓN POLITICA], Candidato.numero AS N,   " & _
      "TipoCandidato.nombre AS CARGO, Candidato.nombre + ' ' + Candidato.apellidop + ' ' + Candidato.apellidom AS [NOMBRE CANDIDATO], " & _
      "CASE WHEN Candidato.sexo = '1' THEN 'MASCULINO' " & _
      "WHEN Candidato.sexo = '2' THEN 'FEMENINO' END AS GENERO,  " & _
      "Candidato.le AS [LE DNI], Clase.nombre AS ESTADO_LISTA, Candidato.observacion AS OBSERVACIÓN,  " & _
      "CASE WHEN Candidato.electo = '1' THEN 'ELECTO' ELSE 'NO ELECTO' END AS ELECTO, " & _
      "TipoEstadoElecto.nombre AS ESTADO_ELECTO, lista.estado  " & _
      "FROM Candidato LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
      "LEFT JOIN TipoCandidato ON Candidato.idtipo = TipoCandidato.codigo " & _
      "LEFT JOIN TipoEstadoElecto ON Candidato.idestadoelecto = TipoEstadoElecto.codigo " & _
      "LEFT JOIN Lista ON Candidato.idlista = Lista.codigo " & _
      "LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
      "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
      "LEFT JOIN Jurados ON Lista.idjurado = Jurados.codigo " & _
      "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
      "WHERE Candidato.codigo <> 0 ? ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito, " & _
      "Organizacion.denominacion, Candidato.numero "
      SqlCandidato = SQLParams(SqlCandidato, sBusca)

     ElseIf sDetalle = False Then
     
      SqlCandidato = "SELECT Ubigeo.region AS REGIÓN, Ubigeo.provincia AS PROVINCIA, Ubigeo.distrito AS DISTRITO, " & _
      "TipoOrganizacion.nombre AS TIPO, Organizacion.denominacion AS [ORGANIZACIÓN POLITICA], lista.estado  " & _
      "FROM Lista " & _
      "LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
      "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
      "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
      "LEFT JOIN Jurados ON Lista.idjurado = Jurados.codigo " & _
      "WHERE Lista.estado <> 2 ? ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito, " & _
      "Organizacion.denominacion "
      SqlCandidato = SQLParams(SqlCandidato, sBusca)
    End If
      
      
      
   Dim Conexion As String
    
   Set LoExcel = CreateObject("Excel.Application")
   Set Libro = LoExcel.Workbooks.Add
   
   Conexion = "ODBC;DRIVER=SQL Server;SERVER=192.168.1.15" & _
   ";UID=secretaria;PWD=secretariaqaz;DATABASE=BaseSecretaria"
      
    LoExcel.Visible = True
    
   With Libro.ActiveSheet.QueryTables.Add(Connection:=Conexion, _
        Destination:=Libro.ActiveSheet.Cells(1, 1), Sql:=SqlCandidato)
       .Refresh
   End With
      

      
   LoExcel.ActiveWorkbook.Activate
  
End Sub
