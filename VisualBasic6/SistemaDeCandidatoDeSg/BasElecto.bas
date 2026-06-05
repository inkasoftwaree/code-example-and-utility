Attribute VB_Name = "BasConsultaElecto"
Option Explicit
Dim SqlLista As String, SqlOrganizacion As String, SqlCandidato As String
Dim LoExcel As Object
Dim Libro As Object

Public Sub PConUbicacionRegional(sCriterio As String, sVer As String, _
Optional sDetalle As String, Optional sOrganizacion As Boolean = False, _
Optional sExcel As Boolean = False)

   Dim sSqlOrganizacion As String
  
   sSql = "SELECT Candidato.numeroelecto AS Numero, ' ' + TipoCandidato.nombre AS Tipo, " & _
   "' ' + Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS Nombre, " & _
   "CASE WHEN Candidato.sexo = '1' THEN 'Masculino' ELSE 'Femenino' END AS Sexo, " & _
   "' ' + Candidato.le AS le, Ubigeo.region AS Region, ' ' + Ubigeo.provincia AS Provincia, " & _
   "' ' + Organizacion.denominacion AS Organizacion, Jurados.nombre AS jurado " & _
   "FROM Candidato " & _
   "LEFT OUTER JOIN Lista ON Candidato.idlista = Lista.codigo " & _
   "LEFT OUTER JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
   "LEFT OUTER JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
   "LEFT OUTER JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
   "LEFT OUTER JOIN Clase ON Candidato.idestado = Clase.codigo " & _
   "LEFT OUTER JOIN TipoCandidato ON Candidato.idtipoelecto = TipoCandidato.codigo " & _
   "WHERE (Candidato.electo = '1') AND (Clase.le = '1') AND lista.idtipo = '1' ? " & _
   "ORDER BY Ubigeo.region, Candidato.numeroelecto"
   sSql = SQLParams(sSql, sVer)
   
 If sExcel = True Then GoTo 10

   sSql = "SHAPE  {" & sSql & "}  AS CANDIDATO " & _
   "COMPUTE CANDIDATO BY   'region'  "
   
10:
If sExcel = False Then
   If RShape.State = adStateOpen Then RShape.Close
   RShape.Source = sSql
   RShape.Open
  
   Set RepElectoUbicacionRegional.DataSource = RShape

   RepElectoUbicacionRegional.Sections("sección6").Controls("TxtRegionA").DataField = "region"


   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtNumeroD").DataMember = "CANDIDATO"
   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtNumeroD").DataField = "numero"
  
   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtTipoD").DataMember = "CANDIDATO"
   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtTipoD").DataField = "tipo"

   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtNombreD").DataMember = "CANDIDATO"
   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtNombreD").DataField = "nombre"
  
   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtLED").DataMember = "CANDIDATO"
   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtLED").DataField = "le"
    

   
   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtProvinciaD").DataMember = "CANDIDATO"
   RepElectoUbicacionRegional.Sections("sección1").Controls("TxtProvinciaD").DataField = "provincia"
   

  

   RepElectoUbicacionRegional.Sections("sección5").Controls("Fun1").DataField = "le"
    

  On Error Resume Next
  Call BasDatos.VerReporte(RepElectoUbicacionRegional, sDetalle)
  On Error GoTo 0
 ElseIf sExcel = True Then
   Dim Conexion As String
    
   Set LoExcel = CreateObject("Excel.Application")
   Set Libro = LoExcel.Workbooks.Add
    

   Conexion = "ODBC;DRIVER=SQL Server;SERVER=192.168.1.15" & _
   ";UID=secretaria;PWD=secretariaqaz;DATABASE=BaseSecretaria"
      
   
   With Libro.ActiveSheet.QueryTables.Add(Connection:=Conexion, _
        Destination:=Libro.ActiveSheet.Cells(1, 1), Sql:=sSql)
       .Refresh
   End With
      
   LoExcel.Visible = True
      
   LoExcel.ActiveWorkbook.Activate
   
   
  
 End If
End Sub

Public Sub PReporte(sCriterio As String, Optional sDetalle As String, Optional Resumen As Boolean = False)
  
   sSql = "SELECT Candidato.numeroelecto AS Numero, ' ' + TipoCandidato.nombre AS Tipo, " & _
   "' ' + Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS Nombre, " & _
   "CASE WHEN Candidato.sexo = '1' THEN 'Masculino' ELSE 'Femenino' END AS Sexo, " & _
   "' ' + Candidato.le AS le, Ubigeo.region AS Region, Ubigeo.provincia AS Provincia, " & _
   "Ubigeo.distrito AS Distrito, ' ' + Organizacion.denominacion AS Organizacion, Jurados.nombre AS jurado, " & _
   "TipoEstadoElecto.nombre AS estado " & _
   "FROM Candidato " & _
   "LEFT OUTER JOIN Lista ON Candidato.idlista = Lista.codigo " & _
   "LEFT OUTER JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
   "LEFT OUTER JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
   "LEFT OUTER JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
   "LEFT OUTER JOIN Clase ON Candidato.idestado = Clase.codigo " & _
   "LEFT OUTER JOIN TipoCandidato ON Candidato.idtipoelecto = TipoCandidato.codigo " & _
   "LEFT OUTER JOIN TipoEstadoElecto ON Candidato.idestadoelecto = TipoEstadoElecto.codigo " & _
   "WHERE (Candidato.electo = '1') AND (Clase.le = '1') ? " & _
   "ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito, Candidato.numeroelecto"
   sSql = SQLParams(sSql, sCriterio)
 
   sSql = "SHAPE (SHAPE (SHAPE {" & sSql & "}  AS CANDIDATO " & _
   "COMPUTE CANDIDATO BY 'region', 'provincia', 'distrito') AS DISTRITO  " & _
   "COMPUTE DISTRITO BY 'region', 'provincia') AS PROVINCIA  " & _
   "COMPUTE PROVINCIA BY 'region' "


   If RShape.State = adStateOpen Then RShape.Close
   RShape.Source = sSql
   RShape.Open
  
   Set RepElectoUbicacion.DataSource = RShape

   RepElectoUbicacion.Sections("sección6").Controls("TxtRegionA").DataField = "region"
    
   RepElectoUbicacion.Sections("sección8").Controls("TxtProvinciaB").DataMember = "PROVINCIA"
   RepElectoUbicacion.Sections("sección8").Controls("TxtProvinciaB").DataField = "provincia"
    
   RepElectoUbicacion.Sections("sección10").Controls("TxtDistritoC").DataMember = "DISTRITO"
   RepElectoUbicacion.Sections("sección10").Controls("TxtDistritoC").DataField = "distrito"

   RepElectoUbicacion.Sections("sección1").Controls("TxtNumeroD").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtNumeroD").DataField = "numero"
  
   RepElectoUbicacion.Sections("sección1").Controls("TxtTipoD").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtTipoD").DataField = "tipo"

   RepElectoUbicacion.Sections("sección1").Controls("TxtNombreD").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtNombreD").DataField = "nombre"
  
   RepElectoUbicacion.Sections("sección1").Controls("TxtLED").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtLED").DataField = "le"
    
   RepElectoUbicacion.Sections("sección1").Controls("TxtOrganizacionD").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtOrganizacionD").DataField = "organizacion"
   
   
   If Resumen = False Then
      RepElectoUbicacion.Sections("sección1").Height = 220
   End If
  
   RepElectoUbicacion.Sections("sección5").Controls("Fun1").DataMember = "DISTRITO"
   RepElectoUbicacion.Sections("sección5").Controls("Fun1").DataField = "distrito"
   
   On Error Resume Next
   Call BasDatos.VerReporte(RepElectoUbicacion, sDetalle)
   On Error GoTo 0

  
End Sub

Public Sub PConUbicacionVoto(sCriterio As String, Optional sDetalle As String, Optional Excel As Boolean = False)


   sSql = "SELECT Ubigeo.region AS REGION, Ubigeo.provincia AS PROVINCIA, " & _
   "Ubigeo.distrito AS distrito, ' ' + Organizacion.denominacion AS ORGANIZACION, Lista.voto AS VOTO, " & _
   "Jurados.nombre AS JURADO FROM Lista " & _
   "LEFT OUTER JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
   "LEFT OUTER JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
   "LEFT OUTER JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
   "WHERE (Organizacion.estado = '1' OR Organizacion.estado = '2') AND Lista.voto > '-1' " & _
   "AND NOT Lista.voto IS NULL ? " & _
   "ORDER BY Lista.voto DESC"
   sSql = SQLParams(sSql, sCriterio)
If Excel = True Then GoTo 10
   sSql = "SHAPE ( SHAPE ( SHAPE {" & sSql & "}  AS ORGANIZACION " & _
   "COMPUTE ORGANIZACION, SUM(ORGANIZACION.voto) AS voto " & _
   "BY  'distrito', 'provincia', 'region') AS DISTRITO " & _
   "COMPUTE DISTRITO BY 'provincia', 'region') AS PROVINCIA " & _
   "COMPUTE PROVINCIA BY 'region' "
   


   If RShape.State = adStateOpen Then RShape.Close
   RShape.Source = sSql
   RShape.Open
  
   Set RepOrganizacionVoto.DataSource = RShape

   RepOrganizacionVoto.Sections("sección6").Controls("TxtRegionA").DataField = "region"
    
   RepOrganizacionVoto.Sections("sección8").Controls("TxtProvinciaB").DataMember = "PROVINCIA"
   RepOrganizacionVoto.Sections("sección8").Controls("TxtProvinciaB").DataField = "provincia"
    
   RepOrganizacionVoto.Sections("sección10").Controls("TxtDistritoC").DataMember = "DISTRITO"
   RepOrganizacionVoto.Sections("sección10").Controls("TxtDistritoC").DataField = "distrito"

  

   RepOrganizacionVoto.Sections("sección1").Controls("TxtOrganizacionD").DataMember = "ORGANIZACION"
   RepOrganizacionVoto.Sections("sección1").Controls("TxtOrganizacionD").DataField = "organizacion"
  
   RepOrganizacionVoto.Sections("sección1").Controls("TxtVotoD").DataMember = "ORGANIZACION"
   RepOrganizacionVoto.Sections("sección1").Controls("TxtVotoD").DataField = "voto"

 RepOrganizacionVoto.Sections("sección11").Controls("TxtTotalVoto").DataMember = "DISTRITO"
   RepOrganizacionVoto.Sections("sección11").Controls("TxtTotalVoto").DataField = "voto"
  
  RepOrganizacionVoto.Sections("sección5").Controls("Fun1").DataMember = "DISTRITO"
  RepOrganizacionVoto.Sections("sección5").Controls("Fun1").DataField = "distrito"
    


  On Error Resume Next
  Call BasDatos.VerReporte(RepOrganizacionVoto, sDetalle)
  On Error GoTo 0
  
  Exit Sub
  
10:
   sSql = "SELECT Ubigeo.region AS REGION, Ubigeo.provincia AS PROVINCIA, " & _
   "Ubigeo.distrito AS distrito, ' ' + Organizacion.denominacion AS ORGANIZACION, Lista.voto AS VOTO, " & _
   "Jurados.nombre AS JURADO FROM Lista " & _
   "LEFT OUTER JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
   "LEFT OUTER JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
   "LEFT OUTER JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
   "WHERE (Organizacion.estado = '1' OR Organizacion.estado = '2') AND Lista.voto > '-1' " & _
   "AND NOT Lista.voto IS NULL ? " & _
   "ORDER BY Lista.ubigeo, Lista.voto DESC"
   sSql = SQLParams(sSql, sCriterio)

     Dim Conexion As String
    
   Set LoExcel = CreateObject("Excel.Application")
   Set Libro = LoExcel.Workbooks.Add
    

   Conexion = "ODBC;DRIVER=SQL Server;SERVER=192.168.1.15" & _
   ";UID=secretaria;PWD=secretariaqaz;DATABASE=BaseSecretaria"
      
   
   With Libro.ActiveSheet.QueryTables.Add(Connection:=Conexion, _
        Destination:=Libro.ActiveSheet.Cells(1, 1), Sql:=sSql)
       .Refresh
   End With
      
   LoExcel.Visible = True
      
   LoExcel.ActiveWorkbook.Activate
    
End Sub

Public Sub PConResumenElectoJurado(sBusca As String, sDetalle As String, _
Optional sResumen As Boolean = False)

  sSql = "SELECT ' ' + Jurados.nombre AS jurado, CASE WHEN Lista.idtipo = 1 THEN ' ' + 'REGIONAL' " & _
  "WHEN Lista.idtipo = 2 THEN ' ' + 'PROVINCIAL' WHEN Lista.idtipo = 3 THEN ' ' + 'DISTRITAL' END AS lista ,' ' + Ubigeo.region AS region, " & _
  "' ' + Ubigeo.provincia AS provincia, ' ' + Ubigeo.distrito AS distrito, " & _
  "CASE WHEN Lista.idtipo = 1 THEN 'Regional' END AS regional, " & _
  "CASE WHEN Lista.idtipo = 2 THEN 'Provincial' END AS provincial, " & _
  "CASE WHEN Lista.idtipo = 3 THEN 'Distrital' END AS distrital " & _
  "FROM Lista " & _
  "LEFT OUTER JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
  "LEFT OUTER JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
  "WHERE (dbo.Lista.codigo IN (SELECT idlista FROM candidato WHERE electo = '1')) ? " & _
  "GROUP BY Jurados.nombre, Lista.idtipo, Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito " & _
  "ORDER BY Jurados.nombre "
  
  sSql = " SHAPE {" & sSql & "} AS LISTA " & _
  "COMPUTE LISTA, COUNT(Lista.regional) AS regional, COUNT(Lista.provincial) AS provincial, " & _
  "COUNT(Lista.distrital) AS distrital  BY  'region','jurado' "
  
  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = SQLParams(sSql, sBusca)
  RShape.Open
  
  Set RepConsultaElectoEstadistica.DataSource = RShape

 
  RepConsultaElectoEstadistica.Sections("sección6").Controls("TxtJuradoA").DataField = "jurado"
  
  RepConsultaElectoEstadistica.Sections("sección7").Controls("TxtRegional").DataField = "regional"
  RepConsultaElectoEstadistica.Sections("sección7").Controls("TxtProvincial").DataField = "provincial"
  RepConsultaElectoEstadistica.Sections("sección7").Controls("TxtDistrital").DataField = "distrital"


  RepConsultaElectoEstadistica.Sections("sección6").Controls("TxtRegionalE").DataField = "regional"
  RepConsultaElectoEstadistica.Sections("sección6").Controls("TxtProvincialE").DataField = "provincial"
  RepConsultaElectoEstadistica.Sections("sección6").Controls("TxtDistritalE").DataField = "distrital"
  
  RepConsultaElectoEstadistica.Sections("sección1").Controls("TxtTipoB").DataMember = "LISTA"
  RepConsultaElectoEstadistica.Sections("sección1").Controls("TxtTipoB").DataField = "tipo"
    
  'RepConsultaElectoEstadistica.Sections("sección1").Controls("TxtRegionB").DataMember = "LISTA"
  RepConsultaElectoEstadistica.Sections("sección6").Controls("TxtRegionA").DataField = "region"

  RepConsultaElectoEstadistica.Sections("sección1").Controls("TxtProvinciaB").DataMember = "LISTA"
  RepConsultaElectoEstadistica.Sections("sección1").Controls("TxtProvinciaB").DataField = "provincia"
  
  RepConsultaElectoEstadistica.Sections("sección1").Controls("TxtDistritoB").DataMember = "LISTA"
  RepConsultaElectoEstadistica.Sections("sección1").Controls("TxtDistritoB").DataField = "distrito"


  RepConsultaElectoEstadistica.Sections("sección5").Controls("Fun1").DataField = "regional"
  RepConsultaElectoEstadistica.Sections("sección5").Controls("Fun2").DataField = "provincial"
  RepConsultaElectoEstadistica.Sections("sección5").Controls("Fun3").DataField = "distrital"
 If sResumen = True Then
 
    RepConsultaElectoEstadistica.Sections("sección2").Controls("L1").Visible = True
    RepConsultaElectoEstadistica.Sections("sección2").Controls("L2").Visible = True
    RepConsultaElectoEstadistica.Sections("sección2").Controls("L3").Visible = True
    RepConsultaElectoEstadistica.Sections("sección2").Controls("L4").Visible = True

    RepConsultaElectoEstadistica.Sections("sección1").Visible = False
    RepConsultaElectoEstadistica.Sections("sección7").Visible = False
    RepConsultaElectoEstadistica.Sections("sección5").Visible = True
    RepConsultaElectoEstadistica.Sections("sección6").Height = 200

    
    RepConsultaElectoEstadistica.Sections("sección6").Controls("TxtRegionalE").Visible = True
    RepConsultaElectoEstadistica.Sections("sección6").Controls("TxtProvincialE").Visible = True
    RepConsultaElectoEstadistica.Sections("sección6").Controls("TxtDistritalE").Visible = True
 End If
 
  On Error Resume Next
     Call BasDatos.VerReporte(RepConsultaElectoEstadistica, sDetalle)
  On Error GoTo 0

End Sub

Public Sub PConUbicacion(sCriterio As String, _
Optional sDetalle As String, Optional sOrganizacion As Boolean = False, _
Optional sExcel As Boolean = False)


   Dim sSqlOrganizacion As String
  
   sSql = "SELECT Ubigeo.Ubigeo As UBIGEO, Candidato.numeroelecto AS Numero, ' ' + TipoCandidato.nombre AS Tipo, " & _
   "' ' + Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS Nombre, " & _
   "CASE WHEN Candidato.sexo = '1' THEN 'Masculino' ELSE 'Femenino' END AS Sexo, " & _
   "' ' + Candidato.le AS le, Ubigeo.region AS Region, Ubigeo.provincia AS Provincia, " & _
   "Ubigeo.distrito AS Distrito, ' ' + Organizacion.denominacion AS Organizacion, Jurados.nombre AS Jurado, " & _
   "TipoEstadoElecto.nombre As Estado, ubigeo.ubigeo as ubigeo, Candidato.observacionelecto as observacion  " & _
   "FROM Candidato " & _
   "LEFT OUTER JOIN Lista ON Candidato.idlista = Lista.codigo " & _
   "LEFT OUTER JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
   "LEFT OUTER JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
   "LEFT OUTER JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
   "LEFT OUTER JOIN Clase ON Candidato.idestado = Clase.codigo " & _
   "LEFT OUTER JOIN TipoCandidato ON Candidato.idtipoelecto = TipoCandidato.codigo " & _
   "LEFT OUTER JOIN TipoEstadoElecto ON Candidato.idestadoelecto = TipoEstadoElecto.codigo " & _
   "WHERE (Candidato.electo = '1') AND (Clase.le = '1') ? " & _
   "ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito, Candidato.numeroelecto"
   sSql = SQLParams(sSql, sCriterio)
   
   If sExcel = True Then GoTo 10

   sSql = "SHAPE (SHAPE (SHAPE {" & sSql & "}  AS CANDIDATO " & _
   "COMPUTE CANDIDATO BY 'region', 'provincia', 'distrito') AS DISTRITO  " & _
   "COMPUTE DISTRITO BY 'region', 'provincia') AS PROVINCIA  " & _
   "COMPUTE PROVINCIA BY 'region' "

10:

If sExcel = False Then
   If RShape.State = adStateOpen Then RShape.Close
   RShape.Source = sSql
   RShape.Open
  
   Set RepElectoUbicacion.DataSource = RShape

   RepElectoUbicacion.Sections("sección6").Controls("TxtRegionA").DataField = "region"
    
   RepElectoUbicacion.Sections("sección8").Controls("TxtProvinciaB").DataMember = "PROVINCIA"
   RepElectoUbicacion.Sections("sección8").Controls("TxtProvinciaB").DataField = "provincia"
    
   RepElectoUbicacion.Sections("sección10").Controls("TxtDistritoC").DataMember = "DISTRITO"
   RepElectoUbicacion.Sections("sección10").Controls("TxtDistritoC").DataField = "distrito"

   RepElectoUbicacion.Sections("sección1").Controls("TxtNumeroD").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtNumeroD").DataField = "numero"
  
   RepElectoUbicacion.Sections("sección1").Controls("TxtTipoD").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtTipoD").DataField = "tipo"

   RepElectoUbicacion.Sections("sección1").Controls("TxtNombreD").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtNombreD").DataField = "nombre"
  
   RepElectoUbicacion.Sections("sección1").Controls("TxtLED").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtLED").DataField = "le"
    
   RepElectoUbicacion.Sections("sección1").Controls("TxtOrganizacionD").DataMember = "CANDIDATO"
   RepElectoUbicacion.Sections("sección1").Controls("TxtOrganizacionD").DataField = "organizacion"
   
   
   If sOrganizacion = False Then
      'RepElectoUbicacion.Sections("sección1").Controls("TxtOrganizacionD").Visible = False
      
      'RepElectoUbicacion.Sections("sección1").Controls("TxtNumeroD").Left = 162
     ' RepElectoUbicacion.Sections("sección1").Controls("TxtTipoD").Left = 567
     ' RepElectoUbicacion.Sections("sección1").Controls("TxtNombreD").Left = 2025
     ' RepElectoUbicacion.Sections("sección1").Controls("TxtLED").Left = 6722
      
      'RepElectoUbicacion.Sections("sección1").Controls("TxtNumeroD").Font.Size = 8
      RepElectoUbicacion.Sections("sección1").Controls("TxtTipoD").Font.Size = 8
      RepElectoUbicacion.Sections("sección1").Controls("TxtNombreD").Font.Size = 8
      RepElectoUbicacion.Sections("sección1").Controls("TxtLED").Font.Size = 8
      
      RepElectoUbicacion.Sections("sección1").Controls("TxtNumeroD").Width = 330
      RepElectoUbicacion.Sections("sección1").Controls("TxtTipoD").Width = 1380
      RepElectoUbicacion.Sections("sección1").Controls("TxtNombreD").Width = 4620
      RepElectoUbicacion.Sections("sección1").Controls("TxtLED").Width = 1050
      
      RepElectoUbicacion.Sections("sección1").Controls("TxtNumeroD").Height = 220
      RepElectoUbicacion.Sections("sección1").Controls("TxtTipoD").Height = 220
      RepElectoUbicacion.Sections("sección1").Controls("TxtNombreD").Height = 220
      RepElectoUbicacion.Sections("sección1").Controls("TxtLED").Height = 220

      
      RepElectoUbicacion.Sections("sección1").Height = 220
      
      
   End If
  
  RepElectoUbicacion.Sections("sección5").Controls("Fun1").DataMember = "DISTRITO"
  RepElectoUbicacion.Sections("sección5").Controls("Fun1").DataField = "distrito"
    

  On Error Resume Next
  Call BasDatos.VerReporte(RepElectoUbicacion, sDetalle)
  On Error GoTo 0
  
ElseIf sExcel = True Then

   Dim Conexion As String
        
   Set LoExcel = CreateObject("Excel.Application")
   Set Libro = LoExcel.Workbooks.Add
 
   Conexion = "ODBC;DRIVER=SQL Server;SERVER=192.168.1.15" & _
   ";UID=secretaria;PWD=secretariaqaz;DATABASE=BaseSecretaria"


  'n1.ConnectionString = "Provider=SQLOLEDB.1;User ID=secretaria;Password=secretariaqaz;" & _
  "Persist Security Info=True;User ID=secretaria;Initial " & _
  "Catalog=BaseSecretaria;Data Source=192.168.1.15"

   With Libro.ActiveSheet.QueryTables.Add(Connection:=Conexion, _
        Destination:=Libro.ActiveSheet.Cells(1, 1), Sql:=sSql)
       .Refresh
   End With
   LoExcel.Visible = True
   LoExcel.ActiveWorkbook.Activate

End If
  
End Sub



