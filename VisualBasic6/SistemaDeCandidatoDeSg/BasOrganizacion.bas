Attribute VB_Name = "BasConsultaOrganizacion"
Option Explicit
Dim SqlLista As String, SqlOrganizacion As String, SqlPersonero As String

Public Sub PUbicacion(sBusca As String, sDetalle As String, _
Optional Resumen As Boolean = False, Optional Personero As Boolean = False)

'sBusca = " AND Organizacion.idtipo = '1' "
sBusca = ""
   SqlOrganizacion = "SELECT Organizacion.codigo AS idorganizacion, " & _
   "TipoOrganizacion.nombre AS tipo, Organizacion.denominacion AS denominacion, 'Región de ' + Ubigeo.region  AS region, " & _
   "'Provincia de ' + Ubigeo.provincia AS provincia, 'Distrito de ' + Ubigeo.distrito AS distrito, " & _
   "CASE WHEN Organizacion.idtipo = '2' THEN 'Región de ' + Ubigeo.region " & _
   "WHEN Organizacion.idtipo = '3'  THEN 'Provincia de ' + Ubigeo.provincia + ' - Región de ' + Ubigeo.region " & _
   "WHEN Organizacion.idtipo = '4' THEN 'Distrito de ' + Ubigeo.distrito + ' -  Provincia de ' + Ubigeo.provincia + " & _
   "' - Región de ' + Ubigeo.region END AS donde, " & _
   "CASE WHEN Organizacion.inscripcion = '1'  THEN 'Resolución Definitiva N° ' +  REPLICATE('0', 5 - LEN(Organizacion.numero)) + CONVERT(char(5),Organizacion.numero) + ' - ' + " & _
   "CONVERT (char(8), Organizacion.fecha,3) + ' - JEE ' + Jurados.nombre " & _
   "WHEN Organizacion.inscripcion = '0' THEN 'Resolución Provisional N° ' +  REPLICATE('0', 5 - LEN(Organizacion.numero)) + CONVERT(char(5),Organizacion.numero) + ' - ' + " & _
   "CONVERT ( char(8), Organizacion.fecha,3) + ' - JEE ' + Jurados.nombre END as jee, " & _
   "Organizacion.direccion AS direccion " & _
   "FROM Organizacion LEFT JOIN Ubigeo ON Organizacion.ubigeo = Ubigeo.ubigeo " & _
   "LEFT JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
   "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
   "WHERE Organizacion.codigo <> 0  AND Organizacion.idtipo = '1' AND Organizacion.estado <> '2' ?  " & _
   "ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito, Organizacion.tipo, Organizacion.idtipo "
   SqlOrganizacion = SQLParams(SqlOrganizacion, sBusca)
  
   SqlPersonero = " SELECT Personero.idorganizacion AS idorganizacion, " & _
   "' Personero ' + TipoPersonero.nombre AS tipo, ' ' + Personero.apellidop + ' ' + Personero.apellidom + ', ' + " & _
   "Personero.nombre AS nombre, ' LE/DNI ' + Personero.le as le " & _
   "FROM Personero LEFT JOIN TipoPersonero ON Personero.idtipo = TipoPersonero.codigo "
  
  sSql = "SHAPE (SHAPE ( SHAPE ( SHAPE { " & SqlOrganizacion & " }  AS ORGANIZACION " & _
  "APPEND ({ " & SqlPersonero & " } AS PERSONERO " & _
  "RELATE idorganizacion TO idorganizacion ) )" & _
  "COMPUTE ORGANIZACION BY  " & _
  "'distrito', 'provincia', 'region') AS DISTRITO " & _
  "COMPUTE DISTRITO BY 'provincia', 'region') AS PROVINCIA " & _
  "COMPUTE PROVINCIA BY 'region'"
    
  If Personero = True Then
      RepOrganizacionUbicacion.Sections("sección1").Visible = True
  End If
  
  If Resumen = True Then
     RepOrganizacionUbicacion.Sections("sección12").Controls("TxtTipoD").Top = 0
     RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDireccionD").Top = 0
     RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDondeD").Top = 0
     RepOrganizacionUbicacion.Sections("sección12").Controls("L1").Top = 0
     RepOrganizacionUbicacion.Sections("sección12").Controls("L2").Top = 0
     RepOrganizacionUbicacion.Sections("sección12").Controls("L3").Top = 0
     
     RepOrganizacionUbicacion.Sections("sección12").Controls("TxtTipoD").Visible = False
     RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDireccionD").Visible = False
     RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDondeD").Visible = False
     RepOrganizacionUbicacion.Sections("sección12").Controls("L1").Visible = False
     RepOrganizacionUbicacion.Sections("sección12").Controls("L2").Visible = False
     RepOrganizacionUbicacion.Sections("sección12").Controls("L3").Visible = False
     
     RepOrganizacionUbicacion.Sections("sección12").Controls("Linea1").Height = 468
     RepOrganizacionUbicacion.Sections("sección12").Controls("Linea2").Height = 468
     RepOrganizacionUbicacion.Sections("sección12").Height = 468
  End If
    
  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = sSql
  RShape.Open
  
  Set RepOrganizacionUbicacion.DataSource = RShape

  RepOrganizacionUbicacion.Sections("sección6").Controls("TxtRegionA").DataField = "region"
    
  RepOrganizacionUbicacion.Sections("sección8").Controls("TxtProvinciaB").DataMember = "PROVINCIA"
  RepOrganizacionUbicacion.Sections("sección8").Controls("TxtProvinciaB").DataField = "provincia"
    
  RepOrganizacionUbicacion.Sections("sección10").Controls("TxtDistritoC").DataMember = "DISTRITO"
  RepOrganizacionUbicacion.Sections("sección10").Controls("TxtDistritoC").DataField = "distrito"
          
  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtTipoD").DataMember = "ORGANIZACION"
  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtTipoD").DataField = "tipo"
            
  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDenominacionD").DataMember = "ORGANIZACION"
  RepOrganizacionUbicacion.Sections("Sección12").Controls("TxtDenominacionD").DataField = "denominacion"
  
  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDondeD").DataMember = "ORGANIZACION"
  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDondeD").DataField = "donde"

  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtJEED").DataMember = "ORGANIZACION"
  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtJEED").DataField = "JEE"
  
  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDireccionD").DataMember = "ORGANIZACION"
  RepOrganizacionUbicacion.Sections("sección12").Controls("TxtDireccionD").DataField = "direccion"
 
  RepOrganizacionUbicacion.Sections("sección1").Controls("TxtTipoE").DataMember = "PERSONERO"
  RepOrganizacionUbicacion.Sections("sección1").Controls("TxtTipoE").DataField = "tipo"

  RepOrganizacionUbicacion.Sections("sección1").Controls("TxtNombreE").DataMember = "PERSONERO"
  RepOrganizacionUbicacion.Sections("sección1").Controls("TxtNombreE").DataField = "nombre"
  
  RepOrganizacionUbicacion.Sections("sección1").Controls("TxtLEE").DataMember = "PERSONERO"
  RepOrganizacionUbicacion.Sections("sección1").Controls("TxtLEE").DataField = "le"
  
  RepOrganizacionUbicacion.Sections("sección11").Controls("Fun1").DataMember = "Organizacion"
  RepOrganizacionUbicacion.Sections("sección11").Controls("Fun1").DataField = "denominacion"
  
  RepOrganizacionUbicacion.Sections("sección9").Controls("Fun2").DataMember = "ORGANIZACION"
  RepOrganizacionUbicacion.Sections("sección9").Controls("Fun2").DataField = "denominacion"
  
  RepOrganizacionUbicacion.Sections("sección7").Controls("Fun3").DataMember = "ORGANIZACION"
  RepOrganizacionUbicacion.Sections("sección7").Controls("Fun3").DataField = "denominacion"

  RepOrganizacionUbicacion.Sections("sección5").Controls("FunTotal").DataMember = "ORGANIZACION"
  RepOrganizacionUbicacion.Sections("sección5").Controls("FunTotal").DataField = "denominacion"
  
  On Error Resume Next
  Call BasDatos.VerReporte(RepOrganizacionUbicacion, sDetalle)
  On Error GoTo 0
End Sub




Public Sub PResumenRegion(sBusca As String, sDetalle As String, Optional sparticipa As Boolean = False)
  
  If sparticipa = True Then
    sBusca = "  AND (Organizacion.codigo IN " & _
    "(SELECT idorganizacion From lista WHERE  estado = '1'))  "
  End If
  
 sSql = "SELECT  ' ' + Ubigeo.region AS region, Ubigeo.provincia AS provincia, " & _
 "Ubigeo.distrito AS distrito, Organizacion.denominacion as denominacion, " & _
 "CASE WHEN Organizacion.idtipo = '2' THEN 'Regional' END AS Regional, " & _
 "CASE WHEN Organizacion.idtipo = '3' THEN 'Provicial' END AS Provincial, " & _
 "CASE WHEN Organizacion.idtipo = '4' THEN 'Distrital' END AS Distrital " & _
 "FROM Organizacion LEFT JOIN Ubigeo ON Organizacion.ubigeo = Ubigeo.ubigeo " & _
 "WHERE Organizacion.idtipo <> '1' AND Organizacion.estado <> '2' ? " & _
 "ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito"
  
  sSql = "SHAPE {" & sSql & "} AS ORGANIZACION " & _
  "COMPUTE ORGANIZACION,COUNT(ORGANIZACION.regional) AS regional, " & _
  "COUNT(ORGANIZACION.provincial) AS provincial, " & _
  "COUNT(ORGANIZACION.distrital) AS distrital, " & _
  "COUNT(ORGANIZACION.denominacion) AS Total " & _
  "By 'region'"

  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = SQLParams(sSql, sBusca)
  RShape.Open
  
  Set RepOrganizacionResumen.DataSource = RShape

  RepOrganizacionResumen.Sections("sección6").Controls("TxtRegionA").DataField = "region"
  RepOrganizacionResumen.Sections("sección6").Controls("TxtRegionalA").DataField = "Regional"
  RepOrganizacionResumen.Sections("sección6").Controls("TxtJEEA").DataField = "Regional"
  RepOrganizacionResumen.Sections("sección6").Controls("TxtProvincialA").DataField = "Provincial"
  RepOrganizacionResumen.Sections("sección6").Controls("TxtDistritalA").DataField = "distrital"
  
  RepOrganizacionResumen.Sections("sección1").Controls("TxtDenominacionB").DataMember = "ORGANIZACION"
  RepOrganizacionResumen.Sections("sección1").Controls("TxtDenominacionB").DataField = "denominacion"

  RepOrganizacionResumen.Sections("sección5").Controls("Fun1").DataField = "regional"
  RepOrganizacionResumen.Sections("sección5").Controls("Fun2").DataField = "provincial"
  RepOrganizacionResumen.Sections("sección5").Controls("Fun3").DataField = "distrital"
    
  RepOrganizacionResumen.Sections("sección5").Controls("FunTotal").DataField = "total"
  
  RepOrganizacionResumen.Sections("sección2").Controls("L1").Width = 4950
  RepOrganizacionResumen.Sections("sección6").Controls("TxtJEEA").Visible = False
  RepOrganizacionResumen.Sections("sección6").Controls("TxtRegionA").Width = 4950


  
  On Error Resume Next
  Call BasDatos.VerReporte(RepOrganizacionResumen, sDetalle)
  On Error GoTo 0

End Sub
Public Sub PRepetido()
   sSql = "SELECT Organizacion.codigo AS idorganizacion, " & _
   "TipoOrganizacion.nombre AS tipo, " & _
   "Organizacion.denominacion AS denominacion, 'Región de ' + Ubigeo.region  AS region, " & _
   "'Provincia de ' + Ubigeo.provincia AS provincia, 'Distrito de ' + Ubigeo.distrito AS distrito, " & _
   "CASE WHEN Organizacion.idtipo = '2' THEN 'Región de ' + Ubigeo.region " & _
   "WHEN Organizacion.idtipo = '3' THEN 'Provincia de ' + Ubigeo.provincia + ' - Región de ' + Ubigeo.region " & _
   "WHEN Organizacion.idtipo = '4' THEN 'Distrito de ' + Ubigeo.distrito + ' -  Provincia de ' + Ubigeo.provincia + " & _
   "' - Región de ' + Ubigeo.region END AS donde, " & _
   "'JEE de ' + Jurados.nombre AS jee, CAST(Organizacion.fecha AS varchar(12)) AS fecha, " & _
   "Organizacion.numero AS numero, Organizacion.direccion AS direccion " & _
   "FROM Organizacion LEFT OUTER JOIN Ubigeo ON Organizacion.ubigeo = Ubigeo.ubigeo " & _
   "LEFT OUTER JOIN Jurados ON ubigeo.idjurado = Jurados.codigo " & _
   "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
   "WHERE (Organizacion.denominacion IN (SELECT denominacion FROM Organizacion GROUP BY " & _
   "denominacion HAVING (COUNT(denominacion) > 1))) ORDER BY Organizacion.denominacion, Organizacion.idtipo"

  
  sSql = "SHAPE {" & sSql & "} AS ORGANIZACION " & _
  "COMPUTE ORGANIZACION BY 'denominacion' "

  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = sSql
  RShape.Open
  
  Set RepOrganizacionRepetido.DataSource = RShape

  RepOrganizacionRepetido.Sections("sección6").Controls("TxtDenominacionA").DataField = "denominacion"
 
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtTipoB").DataMember = "ORGANIZACION"
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtTipoB").DataField = "tipo"
            
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtDenominacionB").DataMember = "ORGANIZACION"
  RepOrganizacionRepetido.Sections("Sección1").Controls("TxtDenominacionB").DataField = "denominacion"
  
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtDondeB").DataMember = "ORGANIZACION"
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtDondeB").DataField = "donde"

  RepOrganizacionRepetido.Sections("sección1").Controls("TxtJEEB").DataMember = "ORGANIZACION"
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtJEEB").DataField = "JEE"
  
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtFechaB").DataMember = "ORGANIZACION"
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtFechaB").DataField = "fecha"

  RepOrganizacionRepetido.Sections("sección1").Controls("TxtNumeroB").DataMember = "ORGANIZACION"
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtNumeroB").DataField = "numero"
  
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtDireccionB").DataMember = "ORGANIZACION"
  RepOrganizacionRepetido.Sections("sección1").Controls("TxtDireccionB").DataField = "direccion"
  
  On Error Resume Next
  Call BasDatos.VerReporte(RepOrganizacionRepetido, "Organizaciones Politicas con la Denominacion Igual")
  On Error GoTo 0
  
End Sub



 Public Sub PResumenJEE(sBusca As String, sDetalle As String)

  sSql = "SELECT ' ' + Jurados.nombre as JEE, ' ' + Ubigeo.region AS region, Organizacion.denominacion as denominacion, " & _
  "CASE WHEN Organizacion.idtipo = '2' THEN 'Regional' END AS Regional, " & _
  "CASE WHEN Organizacion.idtipo = '3' THEN 'Provicial' END AS Provincial, " & _
  "CASE WHEN Organizacion.idtipo = '4' THEN 'Distrital' END AS Distrital " & _
  "FROM Organizacion LEFT JOIN Ubigeo ON Organizacion.ubigeo = Ubigeo.ubigeo " & _
  "LEFT JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
  "WHERE Organizacion.idtipo <> '1' AND Organizacion.estado <> '2' ? ORDER BY Ubigeo.region, Jurados.nombre"
  
  sSql = "SHAPE {" & sSql & "} AS ORGANIZACION " & _
  "COMPUTE ORGANIZACION,COUNT(ORGANIZACION.regional) AS regional, " & _
  "COUNT(ORGANIZACION.provincial) AS provincial, " & _
  "COUNT(ORGANIZACION.distrital) AS distrital, " & _
  "COUNT(ORGANIZACION.denominacion) AS Total " & _
  "By  'region', 'JEE'"

  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = SQLParams(sSql, sBusca)
  RShape.Open
  
  Set RepOrganizacionResumen.DataSource = RShape

  RepOrganizacionResumen.Sections("sección6").Controls("TxtRegionA").DataField = "region"
  RepOrganizacionResumen.Sections("sección6").Controls("TxtJEEA").DataField = "JEE"
  RepOrganizacionResumen.Sections("sección6").Controls("TxtRegionalA").DataField = "Regional"
  RepOrganizacionResumen.Sections("sección6").Controls("TxtProvincialA").DataField = "Provincial"
  RepOrganizacionResumen.Sections("sección6").Controls("TxtDistritalA").DataField = "distrital"
  
  RepOrganizacionResumen.Sections("sección1").Controls("TxtDenominacionB").DataMember = "ORGANIZACION"
  RepOrganizacionResumen.Sections("sección1").Controls("TxtDenominacionB").DataField = "denominacion"
  
  RepOrganizacionResumen.Sections("sección2").Controls("L2").Caption = " Jurado Electoral Especial"

  RepOrganizacionResumen.Sections("sección5").Controls("Fun1").DataField = "regional"
  RepOrganizacionResumen.Sections("sección5").Controls("Fun2").DataField = "provincial"
  RepOrganizacionResumen.Sections("sección5").Controls("Fun3").DataField = "distrital"
  
  RepOrganizacionResumen.Sections("sección5").Controls("FunTotal").DataField = "total"
  
  On Error Resume Next
  Call BasDatos.VerReporte(RepOrganizacionResumen, sDetalle)
  On Error GoTo 0

End Sub

Public Sub ConsultaOrganizacion(sBusca As String)

   'sBusca = " AND Organizacion.idtipo = '1' "
   
   'AND Organizacion.idtipo = '2' AND Organizacion.estado <> '2'
   
   sBusca = ""

   SqlOrganizacion = "SELECT Organizacion.codigo AS idorganizacion, " & _
   "TipoOrganizacion.nombre AS tipo, Organizacion.denominacion AS denominacion, Ubigeo.region  AS region, " & _
   "Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito, " & _
   "CASE WHEN Organizacion.idtipo = '2' THEN 'Región de ' + Ubigeo.region " & _
   "WHEN Organizacion.idtipo = '3'  THEN 'Provincia de ' + Ubigeo.provincia + ' - Región de ' + Ubigeo.region " & _
   "WHEN Organizacion.idtipo = '4' THEN 'Distrito de ' + Ubigeo.distrito + ' -  Provincia de ' + Ubigeo.provincia + " & _
   "' - Región de ' + Ubigeo.region END AS donde, " & _
   "CASE WHEN Organizacion.inscripcion = '1'  THEN 'Resolución Definitiva N° ' +  REPLICATE('0', 5 - LEN(Organizacion.numero)) + CONVERT(char(5),Organizacion.numero) + ' - ' + " & _
   "CONVERT (char(8), Organizacion.fecha,3) + ' - JEE ' + Jurados.nombre " & _
   "WHEN Organizacion.inscripcion = '0' THEN 'Resolución Provisional N° ' +  REPLICATE('0', 5 - LEN(Organizacion.numero)) + CONVERT(char(5),Organizacion.numero) + ' - ' + " & _
   "CONVERT ( char(8), Organizacion.fecha,3) + ' - JEE ' + Jurados.nombre END as jee, " & _
   "Organizacion.direccion AS direccion " & _
   "FROM Organizacion LEFT JOIN Ubigeo ON Organizacion.ubigeo = Ubigeo.ubigeo " & _
   "LEFT JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
   "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
   "WHERE Organizacion.codigo <> 0  " & sBusca & _
   "ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito, Organizacion.tipo, Organizacion.idtipo "
   
   
   'SqlOrganizacion = SQLParams(SqlOrganizacion, sBusca)

   Dim LoExcel As Object
   Dim Libro As Object

   Dim Conexion As String
   
   Set LoExcel = CreateObject("Excel.Application")
   Set Libro = LoExcel.Workbooks.Add

   Conexion = "ODBC;DRIVER=SQL Server;SERVER=192.168.1.15" & _
   ";UID=secretaria;PWD=secretariaqaz;DATABASE=BaseSecretaria"

   With Libro.ActiveSheet.QueryTables.Add(Connection:=Conexion, _
        Destination:=Libro.ActiveSheet.Cells(1, 1), Sql:=SqlOrganizacion)
       .Refresh
   End With
   LoExcel.Visible = True
   LoExcel.ActiveWorkbook.Activate

End Sub
