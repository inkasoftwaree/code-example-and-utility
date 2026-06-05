Option Explicit On
Option Strict On
Imports System
Imports System.Collections
Imports System.Collections.Generic
Imports System.Web
Imports System.Web.Caching

Public Class CACHE_MANAGER
    Private Shared ReadOnly _cache As Cache

    Shared Sub New()
        Dim _cacheActual As HttpContext = HttpContext.Current
        If _cacheActual Is Nothing = False Then
            _cache = _cacheActual.Cache
        Else
            _cache = HttpRuntime.Cache
        End If
    End Sub

    Private Sub New()
    End Sub

    Public Shared Sub Limpiar()
        Dim enumerador As IDictionaryEnumerator = _cache.GetEnumerator()
        While enumerador.MoveNext()
            _cache.Remove(enumerador.Key.ToString())
        End While
    End Sub

    Public Shared Function GetValorCache(ByVal key As String) As Object
        Return _cache(key)
    End Function


    Public Shared Sub SetValorCache(ByVal key As String, ByVal obj As Object)
        SetValorCache(key, obj, Nothing)
    End Sub

    Public Shared Sub SetValorCache(ByVal key As String, ByVal obj As Object, ByVal dep As CacheDependency)
        If obj Is Nothing = False Then
            _cache.Insert(key, obj, dep, DateTime.MaxValue, TimeSpan.Zero, CacheItemPriority.AboveNormal, _
             Nothing)
        End If
    End Sub

    Public Shared Sub Eliminar(ByVal key As String)
        _cache.Remove(key)
    End Sub

  
End Class

