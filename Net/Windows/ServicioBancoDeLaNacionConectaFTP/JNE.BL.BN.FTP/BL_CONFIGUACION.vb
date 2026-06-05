'Option Strict On
'Option Explicit On
'Imports Oracle.DataAccess.Client
'Imports Oracle.DataAccess.Types
'Imports JNE.UTILITARIO
'Imports JNE.UTILITARIO.Funciones
'''' -----------------------------------------------------------------------------
'''' Project	 : BL_ftp
'''' Class	 : BL_CONFIGUACION
' '''
'''' -----------------------------------------------------------------------------
'''' <summary>
' '''
'''' </summary>
'''' <remarks>
'''' </remarks>
'''' <history>
'''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'''' </history>
'''' -----------------------------------------------------------------------------
'Public Class BL_CONFIGUACION
'    Inherits BL_BASE
'    Implements IInterfaz
'    Private data As DA.DA_CONFIGURACION
'    ''' ----------------------------------------------------------------------------- 
'    ''' <summary>
'    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
'    ''' </summary>
'    ''' <param name="cn"></param>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function Agregar(ByVal cn As Object, ByVal param As Object) As Object Implements IInterfaz.Agregar
'        Try
'            Return data.Agregar(cn, param)
'        Catch ex As Exception
'            Throw ex
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    '''   Procedimiento de Negocio para Editar el Registro
'    ''' </summary>
'    ''' <param name="cn"></param>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function Editar(ByVal cn As Object, ByVal param As Object) As Object Implements IInterfaz.Editar
'        Try
'            Return data.Editar(cn, param)
'        Catch ex As Exception
'            Throw ex
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    ''' Procedimiento de Negocio para cambiar de estado al Registro
'    ''' </summary>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function edit_Est_Reg(ByVal param As Object) As Object Implements IInterfaz.edit_Est_Reg
'        Try
'            Return data.edit_Est_Reg(param)
'        Catch ex As Exception
'            Throw ex
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    ''' Procedimiento de Negocio para eliminar un Registro
'    ''' </summary>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function Eliminar(ByVal param As Object) As Object Implements IInterfaz.Eliminar
'        Try
'            Return data.Eliminar(param)
'        Catch ex As Exception
'            Throw ex
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    ''' Procedimiento de Negocio para listar todos lo registros
'    ''' </summary>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function lst(ByVal param As Object) As Object Implements IInterfaz.lst
'        Try
'            Return data.lst(param)
'        Catch ex As Exception
'            Throw ex
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
'    ''' <param name="param">Parametros con los criterios de busqueda</param>
'    ''' <returns>Retorna un registro (DataReader)</returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function id(ByVal param As Object) As Object Implements IInterfaz.ID
'        Dim cn As New OracleConnection(data.TX_ESQUEMA)
'        Dim CONFIGUACION As New BE.BE_CONFIGURACION
'        Dim dr As OracleDataReader = CType(data.ID(cn, param), OracleDataReader)
'        Try
'            If dr.Read Then
'                CONFIGUACION.NO_CONFIGURACION = Dame_Texto(dr("NO_CONFIGURACION"))
'                CONFIGUACION.NO_HOST = Dame_Texto(dr("NO_HOST"))
'                CONFIGUACION.NO_PUERTO = Dame_Texto(dr("NO_PUERTO"))
'                CONFIGUACION.NO_USUARIO = Dame_Texto(dr("NO_USUARIO"))
'                CONFIGUACION.NO_CLAVE = Dame_Texto(dr("NO_CLAVE"))
'                CONFIGUACION.CO_CONFIGURACION = Dame_Entero(dr("CO_CONFIGURACION"))
'            End If
'            Return CONFIGUACION
'        Catch ex As Exception
'            Throw ex
'        Finally
'            If dr.IsClosed = False Then
'                dr.Close()
'            End If
'            dr.Dispose()
'            dr = Nothing
'            cn.Close()
'            cn.Dispose()
'            cn = Nothing
'        End Try
'    End Function

'    Public Sub New()
'        data = New DA.DA_CONFIGURACION
'    End Sub
'    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
'        data.Dispose()
'        data = Nothing
'        MyBase.Finalize()
'    End Sub
'End Class