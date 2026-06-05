VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsArray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Option Explicit
'Option Base 0
'Private Declare Sub CopyMemory1 Lib "kernel32" Alias "RtlMoveMemory" ( _
'    lpDest As Any, _
'    lpSource As Any, _
'    ByVal ByValcbCopy As Long)
'    Private Const LONGBYTES As Long = 4
''Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
'Destination As Any, Source As Any, ByVal Length As Long)
'
'Private Const strModulo As String = "clsArray"
'Dim objFunciones As ClsFunciones
'Dim strSql As String, I As Integer
'Public Sub Ubigeo()
'
'    On Error GoTo ControlErrores
'
'    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
'    Set objConexion = New ClsConexion
'
'    strSql = "SELECT ubiregion AS codigo, region AS nombre FROM Ubigeo " & _
'    "WHERE ubiprovincia = 0 ORDER BY region"
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tRegion
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tRegion(I)
'
'            Dim s As String
'
'            SwapString "" & tRegion(I).Codigo, Rs!Codigo
'            SwapString tRegion(I).Nombre, Rs!Nombre
'
'
'
'
'            'tRegion(I).Codigo = 0 & Rs!Codigo
'            'tRegion(I).Nombre = "" & Rs!Nombre
'
'            Rs.MoveNext
'        Next I
'    End If
'
'    strSql = "SELECT ubiprovincia As codigo, ubiregion, provincia AS nombre FROM Ubigeo " & _
'    "WHERE (ubidistrito = 0) AND (ubiprovincia > 0) ORDER BY ubiregion, provincia"
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tProvincia
'        ReDim Preserve tProvincia(0)
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tProvincia(I)
'            tProvincia(I).Codigo = 0 & Rs!Codigo
'            tProvincia(I).IDRegion = 0 & Rs!ubiregion
'            tProvincia(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    strSql = "Select ubidistrito AS codigo , ubiregion , ubiprovincia, " & _
'    "distrito AS nombre From Ubigeo " & _
'    "Where (ubidistrito > 0) Order By ubiregion, ubiprovincia, distrito"
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tDistrito
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tDistrito(I)
'            tDistrito(I).Codigo = 0 & Rs!Codigo
'            tDistrito(I).IDProvincia = 0 & Rs!ubiprovincia
'            tDistrito(I).IDRegion = 0 & Rs!ubiregion
'            tDistrito(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Sub
'ControlErrores:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    MostrarError Err, strModulo, "Ubigeo"
'End Sub
'Public Sub Materia()
'
'    On Error GoTo ControlErrores
'
'    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
'    Set objConexion = New ClsConexion
'
'    strSql = "SELECT codigo, nombre FROM TipoMateria ORDER BY nombre "
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tMateria
'        ReDim Preserve tMateria(0)
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tMateria(I)
'            tMateria(I).Codigo = 0 & Rs!Codigo
'            tMateria(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Sub
'ControlErrores:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    MostrarError Err, strModulo, "Materia"
'End Sub
'
'Public Sub SubMateria()
'
'    On Error GoTo ControlErrores
'
'    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
'    Set objConexion = New ClsConexion
'
'    strSql = "SELECT codigo, idmateria, nombre FROM SubMateria Order By nombre "
'
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tSubMateria
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tSubMateria(I)
'            tSubMateria(I).Codigo = 0 & Rs!Codigo
'            tSubMateria(I).IDMateria = 0 & Rs!IDMateria
'            tSubMateria(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Sub
'ControlErrores:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    MostrarError Err, strModulo, "SubMateria"
'End Sub
'
'Public Sub Documento()
'
'    On Error GoTo ControlErrores
'
'    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
'    Set objConexion = New ClsConexion
'
'    strSql = "SELECT codigo, nombre FROM TipoDocumento ORDER BY nombre "
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tDocumento
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tDocumento(I)
'            tDocumento(I).Codigo = 0 & Rs!Codigo
'            tDocumento(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Sub
'ControlErrores:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    MostrarError Err, strModulo, "Documento"
'End Sub
'
'Public Sub Procedencia()
'
'    On Error GoTo ControlErrores
'
'    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
'    Set objConexion = New ClsConexion
'
'    strSql = "SELECT codigo, nombre FROM Procedencia ORDER BY nombre "
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tProcedencia
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tProcedencia(I)
'            tProcedencia(I).Codigo = 0 & Rs!Codigo
'            tProcedencia(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Sub
'ControlErrores:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    MostrarError Err, strModulo, "Procedencia"
'End Sub
'
'Public Sub DocumentoGenerado()
'
'    On Error GoTo ControlErrores
'
'    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
'    Set objConexion = New ClsConexion
'
'    strSql = "SELECT codigo, nombre FROM TipoDocGenerado Order BY nombre "
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tDocumentoGenerado
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tDocumentoGenerado(I)
'            tDocumentoGenerado(I).Codigo = 0 & Rs!Codigo
'            tDocumentoGenerado(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Sub
'ControlErrores:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    MostrarError Err, strModulo, "DocumentoGenerado"
'End Sub
'
'Public Sub Responsable()
'
'    On Error GoTo ControlErrores
'
'    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
'    Set objConexion = New ClsConexion
'
'    strSql = "SELECT Personal.codigo AS codigo, " & _
'    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS nombre " & _
'    "FROM Personal Where asignacionexpediente = '1' ORDER BY Personal.idarea, Personal.orden "
'
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tResponsable
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tResponsable(I)
'            tResponsable(I).Codigo = 0 & Rs!Codigo
'            tResponsable(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Sub
'ControlErrores:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    MostrarError Err, strModulo, "Responsable"
'End Sub
'
'
'Public Sub Estado()
'
'    On Error GoTo ControlErrores
'
'    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
'    Set objConexion = New ClsConexion
'
'    strSql = "SELECT codigo, nombre FROM Estado ORDER BY nombre "
'
'    Set Rs = objConexion.Consulta(strSql)
'    If Rs.RecordCount <> 0 Then
'        Erase tEstado
'        Rs.MoveFirst
'        For I = 0 To Rs.RecordCount - 1
'            ReDim Preserve tEstado(I)
'            tEstado(I).Codigo = 0 & Rs!Codigo
'            tEstado(I).Nombre = "" & Rs!Nombre
'            Rs.MoveNext
'        Next I
'    End If
'
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Sub
'ControlErrores:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    MostrarError Err, strModulo, "Estado"
'End Sub
'
'Private Sub Class_Initialize()
'    Set objFunciones = New ClsFunciones
'End Sub
'
'Private Sub Class_Terminate()
'    Set objFunciones = Nothing
'End Sub
'Public Sub Arrays()
'    Ubigeo
'    Materia
'    SubMateria
'    Documento
'    DocumentoGenerado
'    Procedencia
'    Responsable
'    Estado
'End Sub
'
'
'
'
'Public Sub SwapString(a As String, b As String)
'    Dim ptr As Long
'
'    CopyMemory1 ptr, ByVal VarPtr(a), LONGBYTES
'    CopyMemory1 ByVal VarPtr(a), ByVal VarPtr(b), LONGBYTES
'    CopyMemory1 ByVal VarPtr(b), ptr, LONGBYTES
'End Sub
'
''No todo termina aquí, tambien podemos intercambiar objetos completos de manera completamente eficiente, he aquí la version:
'
'Public Sub SwapObject(a As Object, b As Object)
'    Dim ptr As Long
'
'    CopyMemory1 ptr, ByVal VarPtr(a), LONGBYTES
'    CopyMemory1 ByVal VarPtr(a), ByVal VarPtr(b), LONGBYTES
'    CopyMemory1 ByVal VarPtr(b), ptr, LONGBYTES
'End Sub
'
'
