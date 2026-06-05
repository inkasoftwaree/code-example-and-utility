Option Strict On
Option Explicit On 
Imports System.Reflection
Imports System
Public Class SERIALIZAR
    Implements IDisposable

    Private Shared TX_TIPO_DATO() As String = {"System.String", "System.Int32"}
    Private Shared sb_criterio As New System.Text.StringBuilder
    Public Shared ReadOnly Property TX_DESCRIPCION_CRITERIO() As String
        Get
            Return sb_criterio.ToString
        End Get
    End Property

    Public Shared Function A_Objeto(ByVal obj As Object, ByVal tx_json As String) As Object
        Dim il As IList = tx_json.Split(Convert.ToChar("~"))
        Dim flags As BindingFlags = BindingFlags.Instance Or BindingFlags.Public Or BindingFlags.DeclaredOnly Or BindingFlags.Static
        Dim t As Type = obj.GetType
        Dim i As Integer = 0
        sb_criterio.Append("<p class='p_Criterio_Busqueda' ><i><b>Criterios aplicados:</b> <br />")

        For i = 0 To il.Count - 1
            If il(i).ToString.Trim.Length > 0 Then

                Dim il_propiedades As IList = CType(il(i), String).Split(Convert.ToChar("|"))
                Dim pr As PropertyInfo() = t.GetProperties(flags)
                Dim arr_atributo As System.Array = Nothing

                Dim o_propiedad As PropertyInfo = t.GetProperty(il_propiedades(0).ToString)

                arr_atributo = o_propiedad.GetCustomAttributes(True)
                If arr_atributo.Length > 0 Then
                    Dim Atributo As System.ComponentModel.DescriptionAttribute = CType(arr_atributo.GetValue(0), System.ComponentModel.DescriptionAttribute)
                    sb_criterio.Append(Atributo.Description & ": " & CType(il_propiedades(1), String) & "<br />")
                End If
                arr_atributo = Nothing
                If il_propiedades(2).ToString = "0" Then
                    o_propiedad.SetValue(obj, CType(il_propiedades(1), String), Nothing)
                ElseIf il_propiedades(2).ToString = "1" Then
                    o_propiedad.SetValue(obj, CType(il_propiedades(1), Int32), Nothing)
                Else

                End If
            End If
        Next
        sb_criterio.Append("</i></p>")
        Return obj

    End Function

    Public Shared Function A_Texto(ByVal obj As Object, Optional ByVal FL_PREFIJO_ID As Boolean = True) As String
        Dim sb As New System.Text.StringBuilder
        Try
            Dim flags As BindingFlags = BindingFlags.Instance _
                           Or BindingFlags.Public _
                           Or BindingFlags.DeclaredOnly _
                           Or BindingFlags.Static Or BindingFlags.GetProperty Or BindingFlags.NonPublic

            Dim t As Type = obj.GetType
            'sb.Append("{")
            'sb.Append("ID:" & t.Name & ",")
            'sb.Append("Propiedades:[")
            'Dim s As String = String.Format("Los miembros públicos de: {0}", t.Name)
            'Console.WriteLine(s)
            'Console.WriteLine(New String("="c, s.Length))
            ''
            'Console.WriteLine("Los campos")
            'Dim cs As FieldInfo() = t.GetFields(flags)
            'For Each m As FieldInfo In cs
            '    Console.WriteLine("   {0}", m.Name)
            'Next
            'Console.WriteLine()
            ''
            'Console.WriteLine("Los métodos")
            'Dim mi As MethodInfo() = t.GetMethods(flags)
            'For Each m As MethodInfo In mi
            '    ' no mostrar los que tienen nombres especiales
            '    ' por ejemplo, las propiedades tendrán dos métodos asociados:
            '    ' get_NombrePropiedad y set_NomprePropiedad
            '    If m.IsSpecialName = False Then
            '        Console.WriteLine("   {0}", m.Name)
            '    End If
            'Next
            'Console.WriteLine()
            ''
            'Console.WriteLine("Las propiedades")

            Dim pr As PropertyInfo() = t.GetProperties()

            'Dim prs() As MethodInfo = t.UnderlyingSystemType

            'For Each m As MemberInfo In prs
            '    If m.Name = "ID_EST_REG" Then
            '        Dim o As String = ""
            '    End If
            '    'If Not m.GetValue(obj, Nothing) Is Nothing Then
            '    '    If m.GetValue(obj, Nothing).ToString.Trim.Length > 0 Then

            '    '        If m.GetValue(obj, Nothing).GetType.ToString = "System.String" Then

            '    '            sb.Append(m.Name & "|" & m.GetValue(obj, Nothing).ToString & "|0~")

            '    '        ElseIf m.GetValue(obj, Nothing).GetType.ToString = "System.Int32" Then
            '    '            If CType(m.GetValue(obj, Nothing), Integer) > 0 Then
            '    '                sb.Append(m.Name & "|" & m.GetValue(obj, Nothing).ToString & "|1~")
            '    '            End If
            '    '        End If

            '    '    End If
            '    'End If
            '    'Dim typ As System.Type = obj.GetType
            '    'Dim o(0) As Object
            '    'Dim aa As Object = typ.InvokeMember(m.Name, BindingFlags.PutRefDispProperty, Nothing, t.Name, o)
            '    'Console.WriteLine("   {0}", m.Name)
            'Next



            For Each m As PropertyInfo In pr
                'If m.Name = "ID_EST_REG" Then
                '    Dim o As String = ""
                'End If
                If m.Name.ToUpper <> "TX_USU_ELI" And _
                    m.Name.ToUpper <> "TX_USU_MOD" And _
                    m.Name.ToUpper <> "TX_USU_CRE" And (FL_PREFIJO_ID = True And m.Name.ToUpper.Substring(0, 3) = "ID_") Then
                    If Not m.GetValue(obj, Nothing) Is Nothing Then
                        If m.GetValue(obj, Nothing).ToString.Trim.Length > 0 Then

                            If m.GetValue(obj, Nothing).GetType.ToString = "System.String" Then

                                sb.Append(m.Name & "|" & m.GetValue(obj, Nothing).ToString & "|0~")

                            ElseIf m.GetValue(obj, Nothing).GetType.ToString = "System.Int32" Then
                                If CType(m.GetValue(obj, Nothing), Integer) > 0 Then
                                    sb.Append(m.Name & "|" & m.GetValue(obj, Nothing).ToString & "|1~")
                                End If
                            End If

                        End If
                    End If
                End If
                'Dim typ As System.Type = obj.GetType
                'Dim o(0) As Object
                'Dim aa As Object = typ.InvokeMember(m.Name, BindingFlags.PutRefDispProperty, Nothing, t.Name, o)
                'Console.WriteLine("   {0}", m.Name)
            Next
            'Console.WriteLine()
            ''
            'Console.WriteLine("Los eventos")
            'Dim evs As EventInfo() = t.GetEvents(flags)
            'For Each m As EventInfo In evs
            '    Console.WriteLine("   {0}", m.Name)
            'Next
            'Console.WriteLine()
            ''sb.Append(" ] ")
            ''sb.Append(" } ")


            Return sb.ToString
        Catch ex As Exception
            Throw ex
        Finally
            sb = Nothing
        End Try
    End Function

    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes

    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                ' TODO: Liberar otro estado (objetos administrados).
            End If

            ' TODO: Liberar su propio estado (objetos no administrados).
            ' TODO: Establecer campos grandes como Null.
        End If
        Me.disposedValue = True
    End Sub

#Region " IDisposable Support "
    ' Visual Basic agregó este código para implementar correctamente el modelo descartable.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region
End Class
