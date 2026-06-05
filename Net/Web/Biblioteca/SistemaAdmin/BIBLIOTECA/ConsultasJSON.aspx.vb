Option Strict On
Option Explicit On
Imports System.Web.Script.Services
Imports System.Web.Script.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE, BL
Imports System.Text
Imports System.Linq
Partial Class ConsultasJSON
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            Dim TX_CRITERIO As String = fCambiaMayusculas(Request("name_startsWith"))
            If Request("featureClass").ToString = "PAIS" Then
                pPais(TX_CRITERIO)
            ElseIf Request("featureClass").ToString = "EDITORIAL" Then
                pEditorial(TX_CRITERIO)
            ElseIf Request("featureClass").ToString = "DISTRIBUIDOR" Then
                pDistribuidor(TX_CRITERIO)
            ElseIf Request("featureClass").ToString = "DICCIONARIO1" Then
                pDiccionario(TX_CRITERIO, 1)
            ElseIf Request("featureClass").ToString = "DICCIONARIO2" Then
                pDiccionario(TX_CRITERIO, 2)
            ElseIf Request("featureClass").ToString = "DICCIONARIO3" Then
                pDiccionario(TX_CRITERIO, 3)
            ElseIf Request("featureClass").ToString = "DESCRIPTOR" Then
                pDescriptor(TX_CRITERIO)
            ElseIf Request("featureClass").ToString = "AUTOR" Then
                pAutor(TX_CRITERIO)
            ElseIf Request("featureClass").ToString = "FUENTE" Then
                pFuente(TX_CRITERIO)
            ElseIf Request("featureClass").ToString = "FUENTEXID" Then
                pFuenteXID(Dame_Entero(TX_CRITERIO))
            ElseIf Request("featureClass").ToString = "CLIENTE" Then
                pCliente(TX_CRITERIO)
            ElseIf Request("featureClass").ToString = "MATERIAL" Then
                Dim BE_MATERIAL As New BE.BE_MATERIAL
                BE_MATERIAL.ID_TIPO_MATERIAL = Dame_Entero(Request("tipoMaterial"))
                BE_MATERIAL.ID_MATERIAL = Dame_Entero(Request("codigoMaterial"))
                If Dame_Entero(Request("opcionBusqueda")) = 1 Then
                    BE_MATERIAL.TX_TITULO_MATERIAL = TX_CRITERIO
                ElseIf Dame_Entero(Request("opcionBusqueda")) = 2 Then
                    BE_MATERIAL.TX_AUTOR_MATERIAL = TX_CRITERIO
                ElseIf Dame_Entero(Request("opcionBusqueda")) = 3 Then
                    BE_MATERIAL.TX_DESCRIPTOR = TX_CRITERIO
                ElseIf Dame_Entero(Request("opcionBusqueda")) = 4 Then
                    BE_MATERIAL.TX_SIGNATURA_BUSQUEDA = TX_CRITERIO
                ElseIf Dame_Entero(Request("opcionBusqueda")) = 5 Then
                    BE_MATERIAL.TX_TODOS = TX_CRITERIO
                End If
                BE_MATERIAL.ID_MATERIAL = Dame_Entero(Request("codigoMaterial"))
                BE_MATERIAL.ID_TIPO_MATERIAL = Dame_Entero(Request("tipoMaterial"))
                pMaterial(CType(Request("flBusca"), Boolean), BE_MATERIAL, Dame_Texto(Request("campoOrden")), Dame_Entero(Request("filasPagina")), Dame_Entero(Request("paginaActual")), Dame_Entero(Request("flAdquisicion")))
            ElseIf Request("featureClass").ToString = "ADQUISICION" Then
                Dim BE_ADQUISICION As New BE.BE_ADQUISICION
                BE_ADQUISICION.ID_MATERIAL = Dame_Entero(Request("ID_MATERIAL"))
                pAdquisicionesXMaterial(CType(Request("flBusca"), Boolean), BE_ADQUISICION, Dame_Texto(Request("campoOrden")), Dame_Entero(Request("filasPagina")), Dame_Entero(Request("paginaActual")))
            End If
            Response.End()
        Catch ex As Exception
            Dim o As String = ""
        End Try
    End Sub


    Private Sub pCliente(ByVal TX_CRITERIO As String)
        Dim _RESULTADO As New List(Of BE.BE_CLIENTE)
        Dim sb As New System.Text.StringBuilder("{""result"":[")
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheCliente")
            If objCache Is Nothing = False Then
                _RESULTADO = fDesSerializar(Of BE.BE_CLIENTE)(_RESULTADO, CType(objCache, String))
            Else
                Dim BL_CLIENTE As New BL.BL_CLIENTE
                Dim BE_CLIENTE As New BE.BE_CLIENTE
                _RESULTADO = BL_CLIENTE.LST_ACTIVOS(BE_CLIENTE)
                _RESULTADO.Sort(New Sorter(Of BE.BE_CLIENTE)("TX_NOMBRE ASC, TX_APELLIDO_P ASC"))
                HttpRuntime.Cache.Insert("cacheCliente", fSerializar(Of BE.BE_CLIENTE)(_RESULTADO), Nothing, DateTime.Now.AddHours(2), Nothing)
                BL_CLIENTE.Dispose()
                BL_CLIENTE = Nothing
                BE_CLIENTE.Dispose()
                BE_CLIENTE = Nothing
            End If
            Dim FL_ENCONTRO As Boolean = False
            Dim I As Integer = 0
            Dim QT_ As Integer = _RESULTADO.Count
            If QT_ > 0 Then
                For I = 1 To QT_
                    Dim TX_NOMBRES As String = _RESULTADO.Item(I - 1).TX_NOMBRE & " " & _
                                               _RESULTADO.Item(I - 1).TX_APELLIDO_P & " " & _
                                               _RESULTADO.Item(I - 1).TX_APELLIDO_M

                    If TX_NOMBRES.ToUpper.Contains(TX_CRITERIO.ToUpper) Then
                        sb.Append("{""value"":""" & _RESULTADO.Item(I - 1).ID_CLIENTE & """,""label"":""" & TX_NOMBRES & """},")
                        FL_ENCONTRO = True
                    End If
                Next I
                If FL_ENCONTRO = True Then
                    sb.Remove(sb.Length - 1, 1)
                End If
            Else
                sb.Append("{""value"":""0"",""label"":""No hay datos""}")
            End If
            sb.Append("]}")
            Response.Write(sb.ToString)
        Catch ex As Exception
            sb.Remove(0, sb.ToString.Length - 1)
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        End Try
    End Sub
    Function fPaginar(Of T)(ByVal LST As List(Of T), ByVal NU_FILAS_POR_PAGINA As Integer) As List(Of T)
        Dim NU_ITEM As Integer = 0
        Dim NU_TOTAL_PAGINAS As Integer = 1
        For I = 0 To LST.Count - 1
            If NU_ITEM >= NU_FILAS_POR_PAGINA Then
                NU_ITEM = 0
                NU_TOTAL_PAGINAS = NU_TOTAL_PAGINAS + 1
            End If
            Dim _ITEM As T = LST.Item(I)
            Dim PROPIEDAD As System.Reflection.PropertyInfo = _ITEM.GetType.GetProperty("NU_PAGINA")
            PROPIEDAD.SetValue(_ITEM, NU_TOTAL_PAGINAS, Nothing)
            NU_ITEM = NU_ITEM + 1
        Next
        Return LST
    End Function

    Private Sub pAdquisicionesXMaterial(ByVal FL_BUSCA As Boolean, _
                         ByVal BE_ADQUISICION As BE.BE_ADQUISICION, _
                         ByVal TX_CAMPO_ORDEN As String, _
                         ByVal NU_FILAS_POR_PAGINA As Integer, _
                         ByVal NU_PAGINA_ACTUAL As Integer)

        Dim sb As New System.Text.StringBuilder("")
        Dim LST_ADQUISICION As New List(Of BE.BE_ADQUISICION)
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim sbAdquisicion As New System.Text.StringBuilder
        Dim NU_TOTAL_PAGINAS As Integer = 0
        Dim _RESULTADO As New List(Of BE.BE_ADQUISICION)
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheAdquisicion")
            If FL_BUSCA = False Then
                LST_ADQUISICION = fDesSerializar(Of BE.BE_ADQUISICION)(LST_ADQUISICION, CType(objCache, String))
                If Not Dame_Texto(TX_CAMPO_ORDEN) Is Nothing Then
                    LST_ADQUISICION.Sort(New Sorter(Of BE.BE_ADQUISICION)(TX_CAMPO_ORDEN))
                    LST_ADQUISICION = fPaginar(Of BE.BE_ADQUISICION)(LST_ADQUISICION, NU_FILAS_POR_PAGINA)
                    HttpRuntime.Cache.Insert("cacheAdquisicion", fSerializar(Of BE.BE_ADQUISICION)(LST_ADQUISICION), Nothing, DateTime.Now.AddHours(2), Nothing)
                End If
            Else
                LST_ADQUISICION = BL_ADQUISICION.lst(BE_ADQUISICION)
                LST_ADQUISICION = fPaginar(Of BE.BE_ADQUISICION)(LST_ADQUISICION, NU_FILAS_POR_PAGINA)
                HttpRuntime.Cache.Insert("cacheAdquisicion", fSerializar(Of BE.BE_ADQUISICION)(LST_ADQUISICION), Nothing, DateTime.Now.AddHours(2), Nothing)
                NU_PAGINA_ACTUAL = 1
            End If
            If LST_ADQUISICION.Count > 0 Then
                NU_TOTAL_PAGINAS = LST_ADQUISICION.Max(Function(c As BE.BE_ADQUISICION) c.NU_PAGINA)
                If NU_PAGINA_ACTUAL > NU_TOTAL_PAGINAS Then NU_PAGINA_ACTUAL = NU_TOTAL_PAGINAS
                _RESULTADO = LST_ADQUISICION.FindAll(Function(c As BE.BE_ADQUISICION) c.NU_PAGINA = NU_PAGINA_ACTUAL)
            Else
                NU_TOTAL_PAGINAS = 0
                NU_PAGINA_ACTUAL = 0
            End If
            sbAdquisicion.Append(fSerializar(Of BE.BE_ADQUISICION)(_RESULTADO))


            Response.Write("{""paginaActual"":""" & NU_PAGINA_ACTUAL & """, ""totalPaginas"":""" & NU_TOTAL_PAGINAS & """,""rowcount"":""" & LST_ADQUISICION.Count & """,""result"":" & sbAdquisicion.ToString & "}")
        Catch ex As Exception
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
            Response.End()
        End Try
    End Sub



    Private Sub pMaterial(ByVal FL_BUSCA As Boolean, _
                          ByVal BE_MATERIAL As BE.BE_MATERIAL, _
                          ByVal TX_CAMPO_ORDEN As String, _
                          ByVal NU_FILAS_POR_PAGINA As Integer, _
                          ByVal NU_PAGINA_ACTUAL As Integer, _
                          ByVal FL_ADQUISICION As Integer)

        Dim sb As New System.Text.StringBuilder("")
        Dim LST_MATERIAL As New List(Of BE.BE_MATERIAL)
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim sbMaterial As New System.Text.StringBuilder
        Dim NU_TOTAL_PAGINAS As Integer = 0
        Dim _RESULTADO As New List(Of BE.BE_MATERIAL)
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheMaterial")
            If FL_BUSCA = False Then
                LST_MATERIAL = fDesSerializar(Of BE.BE_MATERIAL)(LST_MATERIAL, CType(objCache, String))
                If Not Dame_Texto(TX_CAMPO_ORDEN) Is Nothing Then
                    LST_MATERIAL.Sort(New Sorter(Of BE.BE_MATERIAL)(TX_CAMPO_ORDEN))
                    LST_MATERIAL = fPaginar(Of BE.BE_MATERIAL)(LST_MATERIAL, NU_FILAS_POR_PAGINA)
                    HttpRuntime.Cache.Insert("cacheMaterial", fSerializar(Of BE.BE_MATERIAL)(LST_MATERIAL), Nothing, DateTime.Now.AddHours(2), Nothing)
                End If
            Else
                If FL_ADQUISICION = 0 Then
                    LST_MATERIAL = BL_MATERIAL.LST_ACTIVOS(BE_MATERIAL)
                ElseIf FL_ADQUISICION = 1 Then
                    LST_MATERIAL = BL_MATERIAL.LST_ACTIVOS_ADQUISICIONES(BE_MATERIAL)
                End If

                LST_MATERIAL = fPaginar(Of BE.BE_MATERIAL)(LST_MATERIAL, NU_FILAS_POR_PAGINA)
                HttpRuntime.Cache.Insert("cacheMaterial", fSerializar(Of BE.BE_MATERIAL)(LST_MATERIAL), Nothing, DateTime.Now.AddHours(2), Nothing)
                NU_PAGINA_ACTUAL = 1
            End If
            If LST_MATERIAL.Count > 0 Then
                NU_TOTAL_PAGINAS = LST_MATERIAL.Max(Function(c As BE.BE_MATERIAL) c.NU_PAGINA)
                If NU_PAGINA_ACTUAL > NU_TOTAL_PAGINAS Then NU_PAGINA_ACTUAL = NU_TOTAL_PAGINAS
                _RESULTADO = LST_MATERIAL.FindAll(Function(c As BE.BE_MATERIAL) c.NU_PAGINA = NU_PAGINA_ACTUAL)
            Else
                NU_TOTAL_PAGINAS = 0
                NU_PAGINA_ACTUAL = 0
            End If
            sbMaterial.Append(fSerializar(Of BE.BE_MATERIAL)(_RESULTADO))

            Response.Write("{""paginaActual"":""" & NU_PAGINA_ACTUAL & """, ""totalPaginas"":""" & NU_TOTAL_PAGINAS & """,""rowcount"":""" & LST_MATERIAL.Count & """,""result"":" & sbMaterial.ToString & "}")
        Catch ex As Exception
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
            Response.End()
        End Try
    End Sub

    Private Sub pPais(ByVal TX_CRITERIO As String)
        Dim _RESULTADO As New List(Of BE.BE_TIPO)
        Dim sb As New System.Text.StringBuilder("{""result"":[")
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cachePais")
            If objCache Is Nothing = False Then
                _RESULTADO = fDesSerializar(Of BE.BE_TIPO)(_RESULTADO, CType(objCache, String))
            Else
                _RESULTADO = getTipo(11)
                HttpRuntime.Cache.Insert("cachePais", fSerializar(Of BE.BE_TIPO)(_RESULTADO), Nothing, DateTime.Now.AddHours(2), Nothing)
            End If
            Dim FL_ENCONTRO As Boolean = False
            Dim I As Integer = 0
            Dim QT_ As Integer = _RESULTADO.Count
            If QT_ > 0 Then
                For I = 1 To QT_
                    If _RESULTADO.Item(I - 1).TX_TIPO.ToUpper.Contains(TX_CRITERIO.ToUpper) Then
                        sb.Append("{""value"":""" & _RESULTADO.Item(I - 1).ID_TIPO & """,""label"":""" & _RESULTADO.Item(I - 1).TX_TIPO & """},")
                        FL_ENCONTRO = True
                    End If
                Next I
                If FL_ENCONTRO = True Then
                    sb.Remove(sb.Length - 1, 1)
                End If
            Else
                sb.Append("{""value"":""0"",""label"":""No hay datos""}")
            End If
            sb.Append("]}")
            Response.Write(sb.ToString)
        Catch ex As Exception
            sb.Remove(0, sb.ToString.Length - 1)
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        End Try
    End Sub
    Private Sub pDistribuidor(ByVal TX_CRITERIO As String)
        Dim _RESULTADO As New List(Of BE.BE_DISTRIBUIDOR)
        Dim sb As New System.Text.StringBuilder("{""result"":[")
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheDistribuidor")
            If objCache Is Nothing = False Then
                _RESULTADO = fDesSerializar(Of BE.BE_DISTRIBUIDOR)(_RESULTADO, CType(objCache, String))
            Else
                Dim BL_DISTRIBUIDOR As New BL.BL_DISTRIBUIDOR
                Dim BE_DISTRIBUIDOR As New BE.BE_DISTRIBUIDOR
                _RESULTADO = BL_DISTRIBUIDOR.lst_activos(BE_DISTRIBUIDOR)
                _RESULTADO.Sort(New Sorter(Of BE.BE_DISTRIBUIDOR)("TX_DISTRIBUIDOR ASC"))
                HttpRuntime.Cache.Insert("cacheDistribuidor", fSerializar(Of BE.BE_DISTRIBUIDOR)(_RESULTADO), Nothing, DateTime.Now.AddHours(2), Nothing)
                BL_DISTRIBUIDOR.Dispose()
                BL_DISTRIBUIDOR = Nothing
                BE_DISTRIBUIDOR.Dispose()
                BE_DISTRIBUIDOR = Nothing
            End If
            Dim FL_ENCONTRO As Boolean = False
            Dim I As Integer = 0
            Dim QT_ As Integer = _RESULTADO.Count
            If QT_ > 0 Then
                For I = 1 To QT_
                    If _RESULTADO.Item(I - 1).TX_DISTRIBUIDOR.ToUpper.Contains(TX_CRITERIO.ToUpper) Then
                        sb.Append("{""value"":""" & _RESULTADO.Item(I - 1).ID_DISTRIBUIDOR & """,""label"":""" & _RESULTADO.Item(I - 1).TX_DISTRIBUIDOR & """},")
                        FL_ENCONTRO = True
                    End If
                Next I
                If FL_ENCONTRO = True Then
                    sb.Remove(sb.Length - 1, 1)
                End If
            Else
                sb.Append("{""value"":""0"",""label"":""No hay datos""}")
            End If
            sb.Append("]}")
            Response.Write(sb.ToString)
        Catch ex As Exception
            sb.Remove(0, sb.ToString.Length - 1)
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        End Try
    End Sub

    Private Sub pFuenteXID(ByVal ID_FUENTE As Integer)
        Dim BL_FUENTE As New BL_FUENTE
        Dim BE_FUENTE As New BE_FUENTE
        Try
            BE_FUENTE.ID_FUENTE = ID_FUENTE
            BE_FUENTE = BL_FUENTE.ID(BE_FUENTE)
            Response.Write(fSerializar(Of BE_FUENTE)(BE_FUENTE))
        Catch ex As Exception
            Response.Write("{""TX_URL"":""Error al buscar"",""TX_TIPO_FUENTE"":""Error al Buscar""}")
        Finally
            BL_FUENTE.Dispose()
            BL_FUENTE = Nothing
            BE_FUENTE.Dispose()
            BE_FUENTE = Nothing
        End Try
    End Sub

    Private Sub pFuente(ByVal TX_CRITERIO As String)
        Dim _RESULTADO As New List(Of BE_FUENTE)
        Dim sb As New System.Text.StringBuilder("{""result"":[")
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheFuente")
            If objCache Is Nothing = False Then
                _RESULTADO = fDesSerializar(Of BE_FUENTE)(_RESULTADO, CType(objCache, String))
            Else
                Dim BL_FUENTE As New BL_FUENTE
                Dim BE_FUENTE As New BE_FUENTE
                _RESULTADO = BL_FUENTE.LST_ACTIVO(BE_FUENTE)
                _RESULTADO.Sort(New Sorter(Of BE_FUENTE)("TX_FUENTE ASC"))
                HttpRuntime.Cache.Insert("cacheFuente", fSerializar(Of BE_FUENTE)(_RESULTADO), Nothing, DateTime.Now.AddHours(2), Nothing)
                BL_FUENTE.Dispose()
                BL_FUENTE = Nothing
                BE_FUENTE.Dispose()
                BE_FUENTE = Nothing
            End If
            Dim FL_ENCONTRO As Boolean = False
            Dim I As Integer = 0
            Dim QT_ As Integer = _RESULTADO.Count
            If QT_ > 0 Then
                For I = 1 To QT_
                    If _RESULTADO.Item(I - 1).TX_FUENTE.ToUpper.Contains(TX_CRITERIO.ToUpper) Then
                        Dim _ITEM As BE_FUENTE = _RESULTADO.Item(I - 1)
                        'sb.Append("{""value"":""" & _RESULTADO.Item(I - 1).ID_FUENTE & """,""label"":""" & _RESULTADO.Item(I - 1).TX_FUENTE & """},")
                        sb.Append(fSerializar(Of BE_FUENTE)(_ITEM) & ",")
                        FL_ENCONTRO = True
                    End If
                Next I
                If FL_ENCONTRO = True Then
                    sb.Remove(sb.Length - 1, 1)
                End If
            Else
                sb.Append("{""value"":""0"",""label"":""No hay datos""}")
            End If
            sb.Append("]}")
            Response.Write(sb.ToString)
        Catch ex As Exception
            sb.Remove(0, sb.ToString.Length - 1)
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        End Try
    End Sub
    Private Sub pEditorial(ByVal TX_CRITERIO As String)
        Dim _RESULTADO As New List(Of BE.BE_EDITORIAL)
        Dim sb As New System.Text.StringBuilder("{""result"":[")
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheEditorial")
            If objCache Is Nothing = False Then
                _RESULTADO = fDesSerializar(Of BE.BE_EDITORIAL)(_RESULTADO, CType(objCache, String))
            Else
                Dim BL_EDITORIAL As New BL.BL_EDITORIAL
                Dim BE_EDITORIAL As New BE.BE_EDITORIAL
                _RESULTADO = BL_EDITORIAL.lst_activos(BE_EDITORIAL)
                _RESULTADO.Sort(New Sorter(Of BE.BE_EDITORIAL)("TX_EDITORIAL ASC"))
                HttpRuntime.Cache.Insert("cacheEditorial", fSerializar(Of BE.BE_EDITORIAL)(_RESULTADO), Nothing, DateTime.Now.AddHours(2), Nothing)
                BL_EDITORIAL.Dispose()
                BL_EDITORIAL = Nothing
                BE_EDITORIAL.Dispose()
                BE_EDITORIAL = Nothing
            End If
            Dim FL_ENCONTRO As Boolean = False
            Dim I As Integer = 0
            Dim QT_ As Integer = _RESULTADO.Count
            If QT_ > 0 Then
                For I = 1 To QT_
                    If _RESULTADO.Item(I - 1).TX_EDITORIAL.ToUpper.Contains(TX_CRITERIO.ToUpper) Then
                        sb.Append("{""value"":""" & _RESULTADO.Item(I - 1).ID_EDITORIAL & """,""label"":""" & _RESULTADO.Item(I - 1).TX_EDITORIAL & """},")
                        FL_ENCONTRO = True
                    End If
                Next I
                If FL_ENCONTRO = True Then
                    sb.Remove(sb.Length - 1, 1)
                End If
            Else
                sb.Append("{""value"":""0"",""label"":""No hay datos""}")
            End If
            sb.Append("]}")
            Response.Write(sb.ToString)
        Catch ex As Exception
            sb.Remove(0, sb.ToString.Length - 1)
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        End Try
    End Sub

    Private Sub pDiccionario(ByVal TX_CRITERIO As String, ByVal ID_DICCIONARIO As Integer)
        Dim _RESULTADO As New List(Of BE.BE_TIPO)
        Dim sb As New System.Text.StringBuilder("{""result"":[")
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheDiccionario")
            If objCache Is Nothing = False Then
                _RESULTADO = fDesSerializar(Of BE.BE_TIPO)(_RESULTADO, CType(objCache, String))
            Else
                Dim BL_DICCIONARIO As New BL.BL_DICCIONARIO
                _RESULTADO = BL_DICCIONARIO.LST
                _RESULTADO.Sort(New Sorter(Of BE.BE_TIPO)("TX_TIPO ASC"))
                HttpRuntime.Cache.Insert("cacheDiccionario", fSerializar(Of BE.BE_TIPO)(_RESULTADO), Nothing, DateTime.Now.AddHours(2), Nothing)
                BL_DICCIONARIO.Dispose()
                BL_DICCIONARIO = Nothing
            End If
            Dim FL_ENCONTRO As Boolean = False
            Dim I As Integer = 0
            Dim QT_ As Integer = _RESULTADO.Count
            If QT_ > 0 Then
                For I = 1 To QT_
                    If _RESULTADO.Item(I - 1).ID_TIPO.Equals(ID_DICCIONARIO) And _RESULTADO.Item(I - 1).TX_TIPO.ToUpper.Contains(TX_CRITERIO.ToUpper) Then
                        sb.Append("{""value"":""" & I.ToString & """,""label"":""" & _RESULTADO.Item(I - 1).TX_TIPO & """},")
                        FL_ENCONTRO = True
                    End If
                Next I
                If FL_ENCONTRO = True Then
                    sb.Remove(sb.Length - 1, 1)
                End If
            Else
                sb.Append("{""value"":""0"",""label"":""No hay datos""}")
            End If
            sb.Append("]}")
            Response.Write(sb.ToString)
        Catch ex As Exception
            sb.Remove(0, sb.ToString.Length - 1)
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        End Try
    End Sub

    

    Private Sub pAutor(ByVal TX_CRITERIO As String)
        Dim _RESULTADO As New List(Of BE.BE_AUTOR)
        Dim sb As New System.Text.StringBuilder("{""result"":[")
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheAutor")
            If objCache Is Nothing = False Then
                _RESULTADO = fDesSerializar(Of BE.BE_AUTOR)(_RESULTADO, CType(objCache, String))
            Else
                Dim BL_AUTOR As New BL.BL_AUTOR
                Dim BE_AUTOR As New BE.BE_AUTOR
                _RESULTADO = BL_AUTOR.lst_activos(BE_AUTOR)
                _RESULTADO.Sort(New Sorter(Of BE.BE_AUTOR)("TX_AUTOR ASC"))
                HttpRuntime.Cache.Insert("cacheAutor", fSerializar(Of BE.BE_AUTOR)(_RESULTADO), Nothing, DateTime.Now.AddHours(2), Nothing)
                BL_AUTOR.Dispose()
                BL_AUTOR = Nothing
                BE_AUTOR.Dispose()
                BE_AUTOR = Nothing
            End If
            Dim FL_ENCONTRO As Boolean = False
            Dim I As Integer = 0
            Dim QT_ As Integer = _RESULTADO.Count
            If QT_ > 0 Then
                For I = 1 To QT_
                    If _RESULTADO.Item(I - 1).TX_AUTOR.ToUpper.Contains(TX_CRITERIO.ToUpper) Then
                        sb.Append("{""value"":""" & _RESULTADO.Item(I - 1).ID_AUTOR & """,""label"":""" & _RESULTADO.Item(I - 1).TX_AUTOR & """},")
                        FL_ENCONTRO = True
                    End If
                Next I
                If FL_ENCONTRO = True Then
                    sb.Remove(sb.Length - 1, 1)
                End If
            Else
                sb.Append("{""value"":""0"",""label"":""No hay datos""}")
            End If
            sb.Append("]}")
            Response.Write(sb.ToString)
        Catch ex As Exception
            sb.Remove(0, sb.ToString.Length - 1)
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        End Try
    End Sub


    Private Sub pDescriptor(ByVal TX_CRITERIO As String)
        Dim _RESULTADO As New List(Of BE.BE_DESCRIPTOR)
        Dim sb As New System.Text.StringBuilder("{""result"":[")
        Try
            Dim objCache As Object = HttpRuntime.Cache.Get("cacheDescriptor")
            If objCache Is Nothing = False Then
                _RESULTADO = fDesSerializar(Of BE.BE_DESCRIPTOR)(_RESULTADO, CType(objCache, String))
            Else
                Dim BL_DESCRIPTOR As New BL.BL_DESCRIPTOR
                Dim BE_DESCRIPTOR As New BE.BE_DESCRIPTOR
                _RESULTADO = BL_DESCRIPTOR.LST_ACTIVOS(BE_DESCRIPTOR)
                _RESULTADO.Sort(New Sorter(Of BE.BE_DESCRIPTOR)("TX_DESCRIPTOR ASC"))
                HttpRuntime.Cache.Insert("cacheDescriptor", fSerializar(Of BE.BE_DESCRIPTOR)(_RESULTADO), Nothing, DateTime.Now.AddHours(2), Nothing)
                BL_DESCRIPTOR.Dispose()
                BL_DESCRIPTOR = Nothing
                BE_DESCRIPTOR.Dispose()
                BE_DESCRIPTOR = Nothing
            End If
            Dim FL_ENCONTRO As Boolean = False
            Dim I As Integer = 0
            Dim QT_ As Integer = _RESULTADO.Count
            If QT_ > 0 Then
                For I = 1 To QT_
                    If _RESULTADO.Item(I - 1).TX_DESCRIPTOR.ToUpper.Contains(TX_CRITERIO.ToUpper) Then
                        sb.Append("{""value"":""" & _RESULTADO.Item(I - 1).ID_DESCRIPTOR & """,""label"":""" & _RESULTADO.Item(I - 1).TX_DESCRIPTOR & """},")
                        FL_ENCONTRO = True
                    End If
                Next I
                If FL_ENCONTRO = True Then
                    sb.Remove(sb.Length - 1, 1)
                End If
            Else
                sb.Append("{""value"":""0"",""label"":""No hay datos""}")
            End If
            sb.Append("]}")
            Response.Write(sb.ToString)
        Catch ex As Exception
            sb.Remove(0, sb.ToString.Length - 1)
            sb.Append("{""result"":[{""value"":""-1"",""label"":""Error al Buscar""}]}")
        End Try
    End Sub
End Class


