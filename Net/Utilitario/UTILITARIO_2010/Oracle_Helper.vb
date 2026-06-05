'===============================================================================
' OraclecleHelper based on Microsoft Data Access Application Block (DAAB) for .NET
' http://msdn.microsoft.com/library/en-us/dnbda/html/daab-rm.asp
'
' OraclecleHelper.cs
'
' This file contains the implementations of the OraclecleHelper and OraclecleHelperParameterCache
' classes.
'
' The DAAB for MS .NET Provider for Oraclecle has been tested in the context of this Nile implementation,
' but has not undergone the generic functional testing that the Oracle version has gone through.
' You can use it in other .NET applications using Oraclecle databases.  For complete docs explaining how to use
' and how it's built go to the originl appblock link. 
' For this sample, the code resides in the Nile namespaces not the Microsoft.ApplicationBlocks namespace
'==============================================================================
Option Strict On
Option Explicit On
Imports System
Imports System.Data
Imports System.Xml
Imports Oracle.DataAccess.Client
Imports System.Collections
Imports System.Exception

' The OracleHelper class is intended to encapsulate high performance, scalable best practices for 
' common uses of OracleClient.

Public NotInheritable Class Oracle_Helper
#Region "private utility methods & constructors"

    Private Sub New()
    End Sub
    Private Shared Sub AttachParameters(ByVal command As OracleCommand, ByVal commandParameters() As OracleParameter)
        Dim p As OracleParameter
        For Each p In commandParameters

            If p.Direction = ParameterDirection.InputOutput And p.Value Is Nothing Then
                p.Value = Nothing
            End If
            command.Parameters.Add(p)
        Next p
    End Sub

    Private Shared Sub AssignParameterValues(ByVal commandParameters() As OracleParameter, ByVal parameterValues() As Object)
        Dim i As Short
        Dim j As Short
        If (commandParameters Is Nothing) And (parameterValues Is Nothing) Then
            Return
        End If

        If commandParameters.Length <> parameterValues.Length Then
            Throw New ArgumentException("Parameter count does not match Parameter Value count.")
        End If

        j = CType(commandParameters.Length - 1, Short)
        For i = 0 To j
            commandParameters(i).Value = parameterValues(i)
        Next
    End Sub

    Private Shared Sub PrepareCommand(ByVal command As OracleCommand, _
                                      ByVal connection As OracleConnection, _
                                      ByVal transaction As OracleTransaction, _
                                      ByVal commandType As CommandType, _
                                      ByVal commandText As String, _
                                      ByVal commandParameters() As OracleParameter)
        If connection.State <> ConnectionState.Open Then
            connection.Open()
        End If

        command.Connection = connection
        command.CommandText = commandText

        If Not (transaction Is Nothing) Then
            command.Transaction.Connection.BeginTransaction()
        End If

        command.CommandType = commandType

        If Not (commandParameters Is Nothing) Then
            AttachParameters(command, commandParameters)
        End If

        Return
    End Sub 'PrepareCommand

#End Region

#Region "ExecuteNonQuery"
    'Public Overloads Shared Function ExecuteNonQuery(ByVal connectionString As String, _
    '                                               ByVal commandType As CommandType, _
    '                                               ByVal commandText As String) As Integer
    '    'pass through the call providing null for the set of OracleParameters
    '    Return ExecuteNonQuery(connectionString, commandType, commandText, CType(Nothing, OracleParameter()))
    'End Function 'ExecuteNonQuery


    'Public Overloads Shared Function ExecuteNonQuery(ByVal connectionString As String, _
    '                                                 ByVal commandType As CommandType, _
    '                                                 ByVal commandText As String, _
    '                                                 ByVal ParamArray commandParameters() As OracleParameter) As Integer
    '    'create & open a OracleConnection, and dispose of it after we are done.
    '    Dim cn As New OracleConnection(connectionString)
    '    Try
    '        cn.Open()

    '        'call the overload that takes a connection in place of the connection string
    '        Return ExecuteNonQuery(cn, commandType, commandText, commandParameters)
    '    Finally
    '        cn.Dispose()
    '    End Try
    'End Function

    'Public Overloads Shared Function ExecuteNonQuery(ByVal connectionString As String, _
    '                                                 ByVal spName As String, _
    '                                                 ByVal ParamArray parameterValues() As Object) As Integer
    '    Dim commandParameters As OracleParameter()

    '    If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '        commandParameters = OracleHelperParameterCache.GetSpParameterSet(connectionString, spName)
    '        AssignParameterValues(commandParameters, parameterValues)
    '        Return ExecuteNonQuery(connectionString, CommandType.StoredProcedure, spName, commandParameters)
    '    Else
    '        Return ExecuteNonQuery(connectionString, CommandType.StoredProcedure, spName)
    '    End If
    'End Function
    Public Overloads Shared Function ExecuteNonQuery(ByVal connection As OracleConnection, _
                                                     ByVal commandType As CommandType, _
                                                     ByVal commandText As String) As Integer
        Return ExecuteNonQuery(connection, commandType, commandText, CType(Nothing, OracleParameter()))

    End Function
    Public Overloads Shared Function ExecuteNonQuery(ByVal connection As OracleConnection, _
                                                     ByVal commandType As CommandType, _
                                                     ByVal commandText As String, _
                                                     ByVal ParamArray commandParameters() As OracleParameter) As Integer
        Dim cmd As New OracleCommand
        Dim retval As Integer
        PrepareCommand(cmd, connection, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters)
        retval = cmd.ExecuteNonQuery()
        cmd.Parameters.Clear()
        Return retval
    End Function
    'Public Overloads Shared Function ExecuteNonQuery(ByVal connection As OracleConnection, _
    '                                                 ByVal spName As String, _
    '                                                 ByVal ParamArray parameterValues() As Object) As Integer
    '    Dim commandParameters As OracleParameter()
    '    If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '        commandParameters = OracleHelperParameterCache.GetSpParameterSet(connection.ConnectionString, spName)
    '        AssignParameterValues(commandParameters, parameterValues)
    '        Return ExecuteNonQuery(connection, CommandType.StoredProcedure, spName, commandParameters)
    '    Else
    '        Return ExecuteNonQuery(connection, CommandType.StoredProcedure, spName)
    '    End If
    'End Function
    'Public Overloads Shared Function ExecuteNonQuery(ByVal transaction As OracleTransaction, _
    '                                                 ByVal commandType As CommandType, _
    '                                                 ByVal commandText As String) As Integer
    '    Return ExecuteNonQuery(transaction, commandType, commandText, CType(Nothing, OracleParameter()))
    'End Function
    'Public Overloads Shared Function ExecuteNonQuery(ByVal transaction As OracleTransaction, _
    '                                                 ByVal commandType As CommandType, _
    '                                                 ByVal commandText As String, _
    '                                                 ByVal ParamArray commandParameters() As OracleParameter) As Integer
    '    Dim cmd As New OracleCommand
    '    Dim retval As Integer
    '    PrepareCommand(cmd, transaction.Connection, transaction, commandType, commandText, commandParameters)
    '    retval = cmd.ExecuteNonQuery()
    '    cmd.Parameters.Clear()
    '    Return retval
    'End Function
    'Public Overloads Shared Function ExecuteNonQuery(ByVal transaction As OracleTransaction, _
    '                                                 ByVal spName As String, _
    '                                                 ByVal ParamArray parameterValues() As Object) As Integer
    '    Dim commandParameters As OracleParameter()

    '    'if we receive parameter values, we need to figure out where they go
    '    If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '        'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '        commandParameters = OracleHelperParameterCache.GetSpParameterSet(transaction.Connection.ConnectionString, spName)

    '        'assign the provided values to these parameters based on parameter order
    '        AssignParameterValues(commandParameters, parameterValues)

    '        'call the overload that takes an array of OracleParameters
    '        Return ExecuteNonQuery(transaction, CommandType.StoredProcedure, spName, commandParameters)
    '        'otherwise we can just call the SP without params
    '    Else
    '        Return ExecuteNonQuery(transaction, CommandType.StoredProcedure, spName)
    '    End If
    'End Function 'ExecuteNonQuery

#End Region

#Region "ExecuteDataset, DataTable"
    'Public Overloads Shared Function ExecuteDataset(ByVal connectionString As String, _
    '                                                ByVal commandType As CommandType, _
    '                                                ByVal commandText As String) As DataSet
    '    Return ExecuteDataset(connectionString, commandType, commandText, CType(Nothing, OracleParameter()))
    'End Function
    'Public Overloads Shared Function ExecuteDataset(ByVal connectionString As String, _
    '                                                ByVal commandType As CommandType, _
    '                                                ByVal commandText As String, _
    '                                                ByVal ParamArray commandParameters() As OracleParameter) As DataSet
    '    Dim cn As New OracleConnection(connectionString)
    '    Try
    '        cn.Open()
    '        Return ExecuteDataset(cn, commandType, commandText, commandParameters)
    '    Finally
    '        cn.Close()
    '        cn.Dispose()
    '    End Try
    'End Function

    'Public Overloads Shared Function ExecuteDataset(ByVal connectionString As String, _
    '                                                ByVal spName As String, _
    '                                                ByVal ParamArray parameterValues() As Object) As DataSet

    '    Dim commandParameters As OracleParameter()
    '    If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '        commandParameters = OracleHelperParameterCache.GetSpParameterSet(connectionString, spName)
    '        AssignParameterValues(commandParameters, parameterValues)
    '        Return ExecuteDataset(connectionString, CommandType.StoredProcedure, spName, commandParameters)
    '    Else
    '        Return ExecuteDataset(connectionString, CommandType.StoredProcedure, spName)
    '    End If
    'End Function
    'Public Overloads Shared Function ExecuteDataset(ByVal connection As OracleConnection, _
    '                                                ByVal commandType As CommandType, _
    '                                                ByVal commandText As String) As DataSet
    '    Return ExecuteDataset(connection, commandType, commandText, CType(Nothing, OracleParameter()))
    'End Function 
    'Public Overloads Shared Function ExecuteDataset(ByVal connection As OracleConnection, _
    '                                                ByVal commandType As CommandType, _
    '                                                ByVal commandText As String, _
    '                                                ByVal ParamArray commandParameters() As OracleParameter) As DataSet

    '    'create a command and prepare it for execution
    '    Dim cmd As New OracleCommand
    '    Dim ds As New DataSet
    '    Dim da As OracleDataAdapter

    '    PrepareCommand(cmd, connection, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters)

    '    'create the DataAdapter & DataSet
    '    da = New OracleDataAdapter(cmd)

    '    'fill the DataSet using default values for DataTable names, etc.
    '    da.Fill(ds)

    '    'detach the OracleParameters from the command object, so they can be used again
    '    cmd.Parameters.Clear()

    '    'return the dataset
    '    Return ds

    'End Function 'ExecuteDataset
    'Public Overloads Shared Function ExecuteDataTable(ByVal connectionString As String, _
    '                                                    ByVal commandType As CommandType, _
    '                                                    ByVal commandText As String, _
    '                                                    ByVal ParamArray commandParameters() As OracleParameter) As DataTable
    '    Dim cn As New OracleConnection(connectionString)
    '    Try
    '        cn.Open()
    '        Return ExecuteDataTable(cn, commandType, commandText, commandParameters)
    '    Finally
    '        cn.Close()
    '        cn.Dispose()
    '    End Try
    'End Function
    Public Overloads Shared Function ExecuteDataTable(ByVal connection As OracleConnection, _
                                                        ByVal commandType As CommandType, _
                                                        ByVal commandText As String, _
                                                        ByVal ParamArray commandParameters() As OracleParameter) As DataTable

        'create a command and prepare it for execution
        Dim cmd As New OracleCommand
        Dim dt As New DataTable
        Dim da As OracleDataAdapter

        PrepareCommand(cmd, connection, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters)

        'create the DataAdapter & DataSet
        da = New OracleDataAdapter(cmd)

        'fill the DataSet using default values for DataTable names, etc.
        da.Fill(dt)

        'detach the OracleParameters from the command object, so they can be used again
        cmd.Parameters.Clear()

        'return the dataset
        Return dt

    End Function 'ExecuteDataTable



    ' Execute a stored procedure via a OracleCommand (that returns a resultset) against the specified OracleConnection 
    ' using the provided parameter values.  This method will discover the parameters for the 
    ' stored procedure, and assign the values based on parameter order.
    ' This method provides no access to output parameters or the stored procedure's return value parameter.
    ' e.g.:  
    ' Dim ds As Dataset = ExecuteDataset(conn, "GetOrders", 24, 36)
    ' Parameters:
    ' -connection - a valid OracleConnection
    ' -spName - the name of the stored procedure
    ' -parameterValues - an array of objects to be assigned as the input values of the stored procedure
    ' Returns: a dataset containing the resultset generated by the command
    'Public Overloads Shared Function ExecuteDataset(ByVal connection As OracleConnection, _
    '                                                ByVal spName As String, _
    '                                                ByVal ParamArray parameterValues() As Object) As DataSet
    '    'Return ExecuteDataset(connection, spName, parameterValues)
    '    Dim commandParameters As OracleParameter()

    '    'if we receive parameter values, we need to figure out where they go
    '    If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '        'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '        commandParameters = OracleHelperParameterCache.GetSpParameterSet(connection.ConnectionString, spName)

    '        'assign the provided values to these parameters based on parameter order
    '        AssignParameterValues(commandParameters, parameterValues)

    '        'call the overload that takes an array of OracleParameters
    '        Return ExecuteDataset(connection, CommandType.StoredProcedure, spName, commandParameters)
    '        'otherwise we can just call the SP without params
    '    Else
    '        Return ExecuteDataset(connection, CommandType.StoredProcedure, spName)
    '    End If

    'End Function 'ExecuteDataset


    ' Execute a OracleCommand (that returns a resultset and takes no parameters) against the provided OracleTransaction. 
    ' e.g.:  
    ' Dim ds As Dataset = ExecuteDataset(trans, CommandType.StoredProcedure, "GetOrders")
    ' Parameters
    ' -transaction - a valid OracleTransaction
    ' -commandType - the CommandType (stored procedure, text, etc.)
    ' -commandText - the stored procedure name or T-Oracle command
    ' Returns: a dataset containing the resultset generated by the command
    'Public Overloads Shared Function ExecuteDataset(ByVal transaction As OracleTransaction, _
    '                                                ByVal commandType As CommandType, _
    '                                                ByVal commandText As String) As DataSet
    '    'pass through the call providing null for the set of OracleParameters
    '    Return ExecuteDataset(transaction, commandType, commandText, CType(Nothing, OracleParameter()))
    'End Function 'ExecuteDataset

    ' Execute a OracleCommand (that returns a resultset) against the specified OracleTransaction
    ' using the provided parameters.
    ' e.g.:  
    ' Dim ds As Dataset = ExecuteDataset(trans, CommandType.StoredProcedure, "GetOrders", new OracleParameter("@prodid", 24))
    ' Parameters
    ' -transaction - a valid OracleTransaction 
    ' -commandType - the CommandType (stored procedure, text, etc.)
    ' -commandText - the stored procedure name or T-Oracle command
    ' -commandParameters - an array of OracleParamters used to execute the command
    ' Returns: a dataset containing the resultset generated by the command
    'Public Overloads Shared Function ExecuteDataset(ByVal transaction As OracleTransaction, _
    '                                                ByVal commandType As CommandType, _
    '                                                ByVal commandText As String, _
    '                                                ByVal ParamArray commandParameters() As OracleParameter) As DataSet
    '    'create a command and prepare it for execution
    '    Dim cmd As New OracleCommand
    '    Dim ds As New DataSet
    '    Dim da As OracleDataAdapter

    '    PrepareCommand(cmd, transaction.Connection, transaction, commandType, commandText, commandParameters)

    '    'create the DataAdapter & DataSet
    '    da = New OracleDataAdapter(cmd)

    '    'fill the DataSet using default values for DataTable names, etc.
    '    da.Fill(ds)

    '    'detach the OracleParameters from the command object, so they can be used again
    '    cmd.Parameters.Clear()

    '    'return the dataset
    '    Return ds
    'End Function 'ExecuteDataset

    ' Execute a stored procedure via a OracleCommand (that returns a resultset) against the specified
    ' OracleTransaction using the provided parameter values.  This method will discover the parameters for the 
    ' stored procedure, and assign the values based on parameter order.
    ' This method provides no access to output parameters or the stored procedure's return value parameter.
    ' e.g.:  
    ' Dim ds As Dataset = ExecuteDataset(trans, "GetOrders", 24, 36)
    ' Parameters:
    ' -transaction - a valid OracleTransaction 
    ' -spName - the name of the stored procedure
    ' -parameterValues - an array of objects to be assigned as the input values of the stored procedure
    ' Returns: a dataset containing the resultset generated by the command
    'Public Overloads Shared Function ExecuteDataset(ByVal transaction As OracleTransaction, _
    '                                                ByVal spName As String, _
    '                                                ByVal ParamArray parameterValues() As Object) As DataSet
    '    Dim commandParameters As OracleParameter()

    '    'if we receive parameter values, we need to figure out where they go
    '    If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '        'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '        commandParameters = OracleHelperParameterCache.GetSpParameterSet(transaction.Connection.ConnectionString, spName)

    '        'assign the provided values to these parameters based on parameter order
    '        AssignParameterValues(commandParameters, parameterValues)

    '        'call the overload that takes an array of OracleParameters
    '        Return ExecuteDataset(transaction, CommandType.StoredProcedure, spName, commandParameters)
    '        'otherwise we can just call the SP without params
    '    Else
    '        Return ExecuteDataset(transaction, CommandType.StoredProcedure, spName)
    '    End If
    'End Function 'ExecuteDataset

#End Region

#Region "ExecuteReader"
    ' this enum is used to indicate whether the connection was provided by the caller, or created by OracleHelper, so that
    ' we can set the appropriate CommandBehavior when calling ExecuteReader()
    Private Enum OracleConnectionOwnership
        'Connection is owned and managed by OracleHelper
        Internal
        'Connection is owned and managed by the caller
        [External]
    End Enum 'OracleConnectionOwnership

    ' Create and prepare a OracleCommand, and call ExecuteReader with the appropriate CommandBehavior.
    ' If we created and opened the connection, we want the connection to be closed when the DataReader is closed.
    ' If the caller provided the connection, we want to leave it to them to manage.
    ' Parameters:
    ' -connection - a valid OracleConnection, on which to execute this command 
    ' -transaction - a valid OracleTransaction, or 'null' 
    ' -commandType - the CommandType (stored procedure, text, etc.) 
    ' -commandText - the stored procedure name or T-Oracle command 
    ' -commandParameters - an array of OracleParameters to be associated with the command or 'null' if no parameters are required 
    ' -connectionOwnership - indicates whether the connection parameter was provided by the caller, or created by OracleHelper 
    ' Returns: OracleDataReader containing the results of the command 
    Private Overloads Shared Function ExecuteReader(ByVal connection As OracleConnection, _
                                                    ByVal transaction As OracleTransaction, _
                                                    ByVal commandType As CommandType, _
                                                    ByVal commandText As String, _
                                                    ByVal commandParameters() As OracleParameter, _
                                                    ByVal connectionOwnership As OracleConnectionOwnership) As OracleDataReader
        'create a command and prepare it for execution
        Dim cmd As New OracleCommand
        'create a reader
        Dim dr As OracleDataReader

        PrepareCommand(cmd, connection, transaction, commandType, commandText, commandParameters)

        ' call ExecuteReader with the appropriate CommandBehavior
        If connectionOwnership = OracleConnectionOwnership.External Then
            dr = cmd.ExecuteReader()
        Else
            dr = cmd.ExecuteReader(CommandBehavior.CloseConnection)
        End If

        'detach the OracleParameters from the command object, so they can be used again
        cmd.Parameters.Clear()

        Return dr
    End Function 'ExecuteReader

    ' Execute a OracleCommand (that returns a resultset and takes no parameters) against the database specified in 
    ' the connection string. 
    ' e.g.:  
    ' Dim dr As OracleDataReader = ExecuteReader(connString, CommandType.StoredProcedure, "GetOrders")
    ' Parameters:
    ' -connectionString - a valid connection string for a OracleConnection 
    ' -commandType - the CommandType (stored procedure, text, etc.) 
    ' -commandText - the stored procedure name or T-Oracle command 
    ' Returns: a OracleDataReader containing the resultset generated by the command 
    'Public Overloads Shared Function ExecuteReader(ByVal connectionString As String, _
    '                                               ByVal commandType As CommandType, _
    '                                               ByVal commandText As String) As OracleDataReader
    '    'pass through the call providing null for the set of OracleParameters
    '    Return ExecuteReader(connectionString, commandType, commandText, CType(Nothing, OracleParameter()))
    'End Function 'ExecuteReader

    'Public Overloads Shared Function ExecuteReader(ByVal connectionString As String, _
    '                                               ByVal commandType As CommandType, _
    '                                               ByVal commandText As String, _
    '                                               ByVal ParamArray commandParameters() As OracleParameter) As OracleDataReader
    '    'create & open a OracleConnection
    '    Dim cn As New OracleConnection(connectionString)
    '    cn.Open()

    '    Try
    '        'call the private overload that takes an internally owned connection in place of the connection string
    '        Return ExecuteReader(cn, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters, OracleConnectionOwnership.Internal)
    '    Catch EX As Exception
    '        Throw EX
    '        'if we fail to return the OracleDatReader, we need to close the connection ourselves
    '    Finally
    '        cn.Dispose()
    '    End Try
    'End Function 'ExecuteReader


    'Public Overloads Shared Function ExecuteReader(ByVal connectionString As String, _
    '                                               ByVal spName As String, _
    '                                               ByVal ParamArray parameterValues() As Object) As OracleDataReader
    '    Dim commandParameters As OracleParameter()

    '    'if we receive parameter values, we need to figure out where they go
    '    If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '        'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '        commandParameters = OracleHelperParameterCache.GetSpParameterSet(connectionString, spName)

    '        'assign the provided values to these parameters based on parameter order
    '        AssignParameterValues(commandParameters, parameterValues)

    '        'call the overload that takes an array of OracleParameters
    '        Return ExecuteReader(connectionString, CommandType.StoredProcedure, spName, commandParameters)
    '        'otherwise we can just call the SP without params
    '    Else
    '        Return ExecuteReader(connectionString, CommandType.StoredProcedure, spName)
    '    End If
    'End Function 'ExecuteReader


    Public Overloads Shared Function ExecuteReader(ByVal connection As OracleConnection, _
                                                   ByVal commandType As CommandType, _
                                                   ByVal commandText As String) As OracleDataReader

        Return ExecuteReader(connection, commandType, commandText, CType(Nothing, OracleParameter()))

    End Function 'ExecuteReader

    Public Overloads Shared Function ExecuteReader(ByVal connection As OracleConnection, _
                                                   ByVal commandType As CommandType, _
                                                   ByVal commandText As String, _
                                                   ByVal ParamArray commandParameters() As OracleParameter) As OracleDataReader
        'pass through the call to private overload using a null transaction value
        Return ExecuteReader(connection, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters, OracleConnectionOwnership.External)

    End Function 'ExecuteReader

    Public Overloads Shared Function ExecuteReader(ByVal connection As OracleConnection, _
                                                   ByVal spName As String, _
                                                   ByVal ParamArray parameterValues() As Object) As OracleDataReader
        Dim commandParameters As OracleParameter()
        If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
            commandParameters = OracleHelperParameterCache.GetSpParameterSet(connection.ConnectionString, spName)
            AssignParameterValues(commandParameters, parameterValues)
            Return ExecuteReader(connection, CommandType.StoredProcedure, spName, commandParameters)
        Else
            Return ExecuteReader(connection, CommandType.StoredProcedure, spName)
        End If
    End Function

    Public Overloads Shared Function ExecuteReader(ByVal transaction As OracleTransaction, _
                                                   ByVal commandType As CommandType, _
                                                   ByVal commandText As String) As OracleDataReader
        Return ExecuteReader(transaction, commandType, commandText, CType(Nothing, OracleParameter()))
    End Function
    Public Overloads Shared Function ExecuteReader(ByVal transaction As OracleTransaction, _
                                                   ByVal commandType As CommandType, _
                                                   ByVal commandText As String, _
                                                   ByVal ParamArray commandParameters() As OracleParameter) As OracleDataReader
        Return ExecuteReader(transaction.Connection, transaction, commandType, commandText, commandParameters, OracleConnectionOwnership.External)
    End Function
    Public Overloads Shared Function ExecuteReader(ByVal transaction As OracleTransaction, _
                                                   ByVal spName As String, _
                                                   ByVal ParamArray parameterValues() As Object) As OracleDataReader
        Dim commandParameters As OracleParameter()
        If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
            commandParameters = OracleHelperParameterCache.GetSpParameterSet(transaction.Connection.ConnectionString, spName)
            AssignParameterValues(commandParameters, parameterValues)
            Return ExecuteReader(transaction, CommandType.StoredProcedure, spName, commandParameters)
        Else
            Return ExecuteReader(transaction, CommandType.StoredProcedure, spName)
        End If
    End Function 'ExecuteReader

#End Region

    '#Region "ExecuteScalar"

    '    ' Execute a OracleCommand (that returns a 1x1 resultset and takes no parameters) against the database specified in 
    '    ' the connection string. 
    '    ' e.g.:  
    '    ' Dim orderCount As Integer = CInt(ExecuteScalar(connString, CommandType.StoredProcedure, "GetOrderCount"))
    '    ' Parameters:
    '    ' -connectionString - a valid connection string for a OracleConnection 
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command
    '    Public Overloads Shared Function ExecuteScalar(ByVal connectionString As String, _
    '                                                   ByVal commandType As CommandType, _
    '                                                   ByVal commandText As String) As Object
    '        'pass through the call providing null for the set of OracleParameters
    '        Return ExecuteScalar(connectionString, commandType, commandText, CType(Nothing, OracleParameter()))
    '    End Function 'ExecuteScalar

    '    ' Execute a OracleCommand (that returns a 1x1 resultset) against the database specified in the connection string 
    '    ' using the provided parameters.
    '    ' e.g.:  
    '    ' Dim orderCount As Integer = Cint(ExecuteScalar(connString, CommandType.StoredProcedure, "GetOrderCount", new OracleParameter("@prodid", 24)))
    '    ' Parameters:
    '    ' -connectionString - a valid connection string for a OracleConnection 
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command 
    '    ' -commandParameters - an array of OracleParamters used to execute the command 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command 
    '    Public Overloads Shared Function ExecuteScalar(ByVal connectionString As String, _
    '                                                   ByVal commandType As CommandType, _
    '                                                   ByVal commandText As String, _
    '                                                   ByVal ParamArray commandParameters() As OracleParameter) As Object
    '        'create & open a OracleConnection, and dispose of it after we are done.
    '        Dim cn As New OracleConnection(connectionString)
    '        Try
    '            cn.Open()

    '            'call the overload that takes a connection in place of the connection string
    '            Return ExecuteScalar(cn, commandType, commandText, commandParameters)
    '        Finally
    '            cn.Close()
    '            cn.Dispose()
    '        End Try
    '    End Function 'ExecuteScalar

    '    ' Execute a stored procedure via a OracleCommand (that returns a 1x1 resultset) against the database specified in 
    '    ' the connection string using the provided parameter values.  This method will discover the parameters for the 
    '    ' stored procedure, and assign the values based on parameter order.
    '    ' This method provides no access to output parameters or the stored procedure's return value parameter.
    '    ' e.g.:  
    '    ' Dim orderCount As Integer = CInt(ExecuteScalar(connString, "GetOrderCount", 24, 36))
    '    ' Parameters:
    '    ' -connectionString - a valid connection string for a OracleConnection 
    '    ' -spName - the name of the stored procedure 
    '    ' -parameterValues - an array of objects to be assigned as the input values of the stored procedure 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command 
    '    Public Overloads Shared Function ExecuteScalar(ByVal connectionString As String, _
    '                                                   ByVal spName As String, _
    '                                                   ByVal ParamArray parameterValues() As Object) As Object
    '        Dim commandParameters As OracleParameter()

    '        'if we receive parameter values, we need to figure out where they go
    '        If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '            'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '            commandParameters = OracleHelperParameterCache.GetSpParameterSet(connectionString, spName)

    '            'assign the provided values to these parameters based on parameter order
    '            AssignParameterValues(commandParameters, parameterValues)

    '            'call the overload that takes an array of OracleParameters
    '            Return ExecuteScalar(connectionString, CommandType.StoredProcedure, spName, commandParameters)
    '            'otherwise we can just call the SP without params
    '        Else
    '            Return ExecuteScalar(connectionString, CommandType.StoredProcedure, spName)
    '        End If
    '    End Function 'ExecuteScalar

    '    ' Execute a OracleCommand (that returns a 1x1 resultset and takes no parameters) against the provided OracleConnection. 
    '    ' e.g.:  
    '    ' Dim orderCount As Integer = CInt(ExecuteScalar(conn, CommandType.StoredProcedure, "GetOrderCount"))
    '    ' Parameters:
    '    ' -connection - a valid OracleConnection 
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command 
    '    Public Overloads Shared Function ExecuteScalar(ByVal connection As OracleConnection, _
    '                                                   ByVal commandType As CommandType, _
    '                                                   ByVal commandText As String) As Object
    '        'pass through the call providing null for the set of OracleParameters
    '        Return ExecuteScalar(connection, commandType, commandText, CType(Nothing, OracleParameter()))
    '    End Function 'ExecuteScalar

    '    ' Execute a OracleCommand (that returns a 1x1 resultset) against the specified OracleConnection 
    '    ' using the provided parameters.
    '    ' e.g.:  
    '    ' Dim orderCount As Integer = CInt(ExecuteScalar(conn, CommandType.StoredProcedure, "GetOrderCount", new OracleParameter("@prodid", 24)))
    '    ' Parameters:
    '    ' -connection - a valid OracleConnection 
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command 
    '    ' -commandParameters - an array of OracleParamters used to execute the command 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command 
    '    Public Overloads Shared Function ExecuteScalar(ByVal connection As OracleConnection, _
    '                                                   ByVal commandType As CommandType, _
    '                                                   ByVal commandText As String, _
    '                                                   ByVal ParamArray commandParameters() As OracleParameter) As Object
    '        'create a command and prepare it for execution
    '        Dim cmd As New OracleCommand
    '        Dim retval As Object

    '        PrepareCommand(cmd, connection, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters)

    '        'execute the command & return the results
    '        retval = cmd.ExecuteScalar()

    '        'detach the OracleParameters from the command object, so they can be used again
    '        cmd.Parameters.Clear()

    '        Return retval

    '    End Function 'ExecuteScalar

    '    ' Execute a stored procedure via a OracleCommand (that returns a 1x1 resultset) against the specified OracleConnection 
    '    ' using the provided parameter values.  This method will discover the parameters for the 
    '    ' stored procedure, and assign the values based on parameter order.
    '    ' This method provides no access to output parameters or the stored procedure's return value parameter.
    '    ' e.g.:  
    '    ' Dim orderCount As Integer = CInt(ExecuteScalar(conn, "GetOrderCount", 24, 36))
    '    ' Parameters:
    '    ' -connection - a valid OracleConnection 
    '    ' -spName - the name of the stored procedure 
    '    ' -parameterValues - an array of objects to be assigned as the input values of the stored procedure 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command 
    '    Public Overloads Shared Function ExecuteScalar(ByVal connection As OracleConnection, _
    '                                                   ByVal spName As String, _
    '                                                   ByVal ParamArray parameterValues() As Object) As Object

    '        Dim commandParameters As OracleParameter()

    '        'if we receive parameter values, we need to figure out where they go
    '        If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '            'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '            commandParameters = OracleHelperParameterCache.GetSpParameterSet(connection.ConnectionString, spName)

    '            'assign the provided values to these parameters based on parameter order
    '            AssignParameterValues(commandParameters, parameterValues)

    '            'call the overload that takes an array of OracleParameters
    '            Return ExecuteScalar(connection, CommandType.StoredProcedure, spName, commandParameters)
    '            'otherwise we can just call the SP without params
    '        Else
    '            Return ExecuteScalar(connection, CommandType.StoredProcedure, spName)
    '        End If

    '    End Function 'ExecuteScalar

    '    ' Execute a OracleCommand (that returns a 1x1 resultset and takes no parameters) against the provided OracleTransaction.
    '    ' e.g.:  
    '    ' Dim orderCount As Integer  = CInt(ExecuteScalar(trans, CommandType.StoredProcedure, "GetOrderCount"))
    '    ' Parameters:
    '    ' -transaction - a valid OracleTransaction 
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command 
    '    Public Overloads Shared Function ExecuteScalar(ByVal transaction As OracleTransaction, _
    '                                                   ByVal commandType As CommandType, _
    '                                                   ByVal commandText As String) As Object
    '        'pass through the call providing null for the set of OracleParameters
    '        Return ExecuteScalar(transaction, commandType, commandText, CType(Nothing, OracleParameter()))
    '    End Function 'ExecuteScalar

    '    ' Execute a OracleCommand (that returns a 1x1 resultset) against the specified OracleTransaction
    '    ' using the provided parameters.
    '    ' e.g.:  
    '    ' Dim orderCount As Integer = CInt(ExecuteScalar(trans, CommandType.StoredProcedure, "GetOrderCount", new OracleParameter("@prodid", 24)))
    '    ' Parameters:
    '    ' -transaction - a valid OracleTransaction  
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command 
    '    ' -commandParameters - an array of OracleParamters used to execute the command 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command 
    '    Public Overloads Shared Function ExecuteScalar(ByVal transaction As OracleTransaction, _
    '                                                   ByVal commandType As CommandType, _
    '                                                   ByVal commandText As String, _
    '                                                   ByVal ParamArray commandParameters() As OracleParameter) As Object
    '        'create a command and prepare it for execution
    '        Dim cmd As New OracleCommand
    '        Dim retval As Object

    '        PrepareCommand(cmd, transaction.Connection, transaction, commandType, commandText, commandParameters)

    '        'execute the command & return the results
    '        retval = cmd.ExecuteScalar()

    '        'detach the OracleParameters from the command object, so they can be used again
    '        cmd.Parameters.Clear()

    '        Return retval

    '    End Function 'ExecuteScalar

    '    ' Execute a stored procedure via a OracleCommand (that returns a 1x1 resultset) against the specified OracleTransaction 
    '    ' using the provided parameter values.  This method will discover the parameters for the 
    '    ' stored procedure, and assign the values based on parameter order.
    '    ' This method provides no access to output parameters or the stored procedure's return value parameter.
    '    ' e.g.:  
    '    ' Dim orderCount As Integer = CInt(ExecuteScalar(trans, "GetOrderCount", 24, 36))
    '    ' Parameters:
    '    ' -transaction - a valid OracleTransaction 
    '    ' -spName - the name of the stored procedure 
    '    ' -parameterValues - an array of objects to be assigned as the input values of the stored procedure 
    '    ' Returns: an object containing the value in the 1x1 resultset generated by the command 
    '    Public Overloads Shared Function ExecuteScalar(ByVal transaction As OracleTransaction, _
    '                                                   ByVal spName As String, _
    '                                                   ByVal ParamArray parameterValues() As Object) As Object
    '        Dim commandParameters As OracleParameter()

    '        'if we receive parameter values, we need to figure out where they go
    '        If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '            'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '            commandParameters = OracleHelperParameterCache.GetSpParameterSet(transaction.Connection.ConnectionString, spName)

    '            'assign the provided values to these parameters based on parameter order
    '            AssignParameterValues(commandParameters, parameterValues)

    '            'call the overload that takes an array of OracleParameters
    '            Return ExecuteScalar(transaction, CommandType.StoredProcedure, spName, commandParameters)
    '            'otherwise we can just call the SP without params
    '        Else
    '            Return ExecuteScalar(transaction, CommandType.StoredProcedure, spName)
    '        End If
    '    End Function 'ExecuteScalar

    '#End Region

    '#Region "ExecuteXmlReader"

    '    ' Execute a OracleCommand (that returns a resultset and takes no parameters) against the provided OracleConnection. 
    '    ' e.g.:  
    '    ' Dim r As XmlReader = ExecuteXmlReader(conn, CommandType.StoredProcedure, "GetOrders")
    '    ' Parameters:
    '    ' -connection - a valid OracleConnection 
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command using "FOR XML AUTO" 
    '    ' Returns: an XmlReader containing the resultset generated by the command 
    '    Public Overloads Shared Function ExecuteXmlReader(ByVal connection As OracleConnection, _
    '                                                      ByVal commandType As CommandType, _
    '                                                      ByVal commandText As String) As XmlReader
    '        'pass through the call providing null for the set of OracleParameters
    '        Return ExecuteXmlReader(connection, commandType, commandText, CType(Nothing, OracleParameter()))
    '    End Function 'ExecuteXmlReader

    '    ' Execute a OracleCommand (that returns a resultset) against the specified OracleConnection 
    '    ' using the provided parameters.
    '    ' e.g.:  
    '    ' Dim r As XmlReader = ExecuteXmlReader(conn, CommandType.StoredProcedure, "GetOrders", new OracleParameter("@prodid", 24))
    '    ' Parameters:
    '    ' -connection - a valid OracleConnection 
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command using "FOR XML AUTO" 
    '    ' -commandParameters - an array of OracleParamters used to execute the command 
    '    ' Returns: an XmlReader containing the resultset generated by the command 
    '    Public Overloads Shared Function ExecuteXmlReader(ByVal connection As OracleConnection, _
    '                                                      ByVal commandType As CommandType, _
    '                                                      ByVal commandText As String, _
    '                                                      ByVal ParamArray commandParameters() As OracleParameter) As XmlReader
    '        'pass through the call using a null transaction value
    '        'Return ExecuteXmlReader(connection, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters)
    '        'create a command and prepare it for execution
    '        Dim cmd As New OracleCommand
    '        Dim retval As XmlReader = Nothing

    '        PrepareCommand(cmd, connection, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters)

    '        'create the DataAdapter & DataSet
    '        'retval = cmd.d1.ExecuteReader

    '        'detach the OracleParameters from the command object, so they can be used again
    '        cmd.Parameters.Clear()

    '        Return retval


    '    End Function 'ExecuteXmlReader

    '    ' Execute a stored procedure via a OracleCommand (that returns a resultset) against the specified OracleConnection 
    '    ' using the provided parameter values.  This method will discover the parameters for the 
    '    ' stored procedure, and assign the values based on parameter order.
    '    ' This method provides no access to output parameters or the stored procedure's return value parameter.
    '    ' e.g.:  
    '    ' Dim r As XmlReader = ExecuteXmlReader(conn, "GetOrders", 24, 36)
    '    ' Parameters:
    '    ' -connection - a valid OracleConnection 
    '    ' -spName - the name of the stored procedure using "FOR XML AUTO" 
    '    ' -parameterValues - an array of objects to be assigned as the input values of the stored procedure 
    '    ' Returns: an XmlReader containing the resultset generated by the command 
    '    Public Overloads Shared Function ExecuteXmlReader(ByVal connection As OracleConnection, _
    '                                                      ByVal spName As String, _
    '                                                      ByVal ParamArray parameterValues() As Object) As XmlReader
    '        Dim commandParameters As OracleParameter()

    '        'if we receive parameter values, we need to figure out where they go
    '        If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '            'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '            commandParameters = OracleHelperParameterCache.GetSpParameterSet(connection.ConnectionString, spName)

    '            'assign the provided values to these parameters based on parameter order
    '            AssignParameterValues(commandParameters, parameterValues)

    '            'call the overload that takes an array of OracleParameters
    '            Return ExecuteXmlReader(connection, CommandType.StoredProcedure, spName, commandParameters)
    '            'otherwise we can just call the SP without params
    '        Else
    '            Return ExecuteXmlReader(connection, CommandType.StoredProcedure, spName)
    '        End If
    '    End Function 'ExecuteXmlReader


    '    ' Execute a OracleCommand (that returns a resultset and takes no parameters) against the provided OracleTransaction
    '    ' e.g.:  
    '    ' Dim r As XmlReader = ExecuteXmlReader(trans, CommandType.StoredProcedure, "GetOrders")
    '    ' Parameters:
    '    ' -transaction - a valid OracleTransaction
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command using "FOR XML AUTO" 
    '    ' Returns: an XmlReader containing the resultset generated by the command 
    '    Public Overloads Shared Function ExecuteXmlReader(ByVal transaction As OracleTransaction, _
    '                                                      ByVal commandType As CommandType, _
    '                                                      ByVal commandText As String) As XmlReader
    '        'pass through the call providing null for the set of OracleParameters
    '        Return ExecuteXmlReader(transaction, commandType, commandText, CType(Nothing, OracleParameter()))
    '    End Function 'ExecuteXmlReader

    '    ' Execute a OracleCommand (that returns a resultset) against the specified OracleTransaction
    '    ' using the provided parameters.
    '    ' e.g.:  
    '    ' Dim r As XmlReader = ExecuteXmlReader(trans, CommandType.StoredProcedure, "GetOrders", new OracleParameter("@prodid", 24))
    '    ' Parameters:
    '    ' -transaction - a valid OracleTransaction
    '    ' -commandType - the CommandType (stored procedure, text, etc.) 
    '    ' -commandText - the stored procedure name or T-Oracle command using "FOR XML AUTO" 
    '    ' -commandParameters - an array of OracleParamters used to execute the command 
    '    ' Returns: an XmlReader containing the resultset generated by the command
    '    Public Overloads Shared Function ExecuteXmlReader(ByVal transaction As OracleTransaction, _
    '                                                      ByVal commandType As CommandType, _
    '                                                      ByVal commandText As String, _
    '                                                      ByVal ParamArray commandParameters() As OracleParameter) As XmlReader
    '        'create a command and prepare it for execution
    '        Dim cmd As New OracleCommand
    '        Dim retval As XmlReader = Nothing

    '        PrepareCommand(cmd, transaction.Connection, transaction, commandType, commandText, commandParameters)

    '        'create the DataAdapter & DataSet
    '        'retval = cmd.ExecuteReader()

    '        'detach the OracleParameters from the command object, so they can be used again
    '        cmd.Parameters.Clear()

    '        Return retval

    '    End Function 'ExecuteXmlReader

    '    ' Execute a stored procedure via a OracleCommand (that returns a resultset) against the specified OracleTransaction 
    '    ' using the provided parameter values.  This method will discover the parameters for the 
    '    ' stored procedure, and assign the values based on parameter order.
    '    ' This method provides no access to output parameters or the stored procedure's return value parameter.
    '    ' e.g.:  
    '    ' Dim r As XmlReader = ExecuteXmlReader(trans, "GetOrders", 24, 36)
    '    ' Parameters:
    '    ' -transaction - a valid OracleTransaction
    '    ' -spName - the name of the stored procedure 
    '    ' -parameterValues - an array of objects to be assigned as the input values of the stored procedure 
    '    ' Returns: a dataset containing the resultset generated by the command
    '    Public Overloads Shared Function ExecuteXmlReader(ByVal transaction As OracleTransaction, _
    '                                                      ByVal spName As String, _
    '                                                      ByVal ParamArray parameterValues() As Object) As XmlReader
    '        Dim commandParameters As OracleParameter()

    '        'if we receive parameter values, we need to figure out where they go
    '        If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
    '            'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
    '            commandParameters = OracleHelperParameterCache.GetSpParameterSet(transaction.Connection.ConnectionString, spName)

    '            'assign the provided values to these parameters based on parameter order
    '            AssignParameterValues(commandParameters, parameterValues)

    '            'call the overload that takes an array of OracleParameters
    '            Return ExecuteXmlReader(transaction, CommandType.StoredProcedure, spName, commandParameters)
    '            'otherwise we can just call the SP without params
    '        Else
    '            Return ExecuteXmlReader(transaction, CommandType.StoredProcedure, spName)
    '        End If
    '    End Function 'ExecuteXmlReader

    '#End Region

End Class

Public NotInheritable Class OracleHelperParameterCache

#Region "private methods, variables, and constructors"


    'Since this class provides only static methods, make the default constructor private to prevent 
    'instances from being created with "new OracleHelperParameterCache()".
    Private Sub New()
    End Sub 'New 

    Private Shared paramCache As Hashtable = Hashtable.Synchronized(New Hashtable)

    ' resolve at run time the appropriate set of OracleParameters for a stored procedure
    ' Parameters:
    ' - connectionString - a valid connection string for a OracleConnection
    ' - spName - the name of the stored procedure
    ' - includeReturnValueParameter - whether or not to include their return value parameter>
    ' Returns: OracleParameter()
    Private Shared Function DiscoverSpParameterSet(ByVal connectionString As String, _
                                                   ByVal spName As String, _
                                                   ByVal includeReturnValueParameter As Boolean, _
                                                   ByVal ParamArray parameterValues() As Object) As OracleParameter()

        Dim cn As New OracleConnection(connectionString)
        Dim cmd As OracleCommand = New OracleCommand(spName, cn)
        Dim discoveredParameters() As OracleParameter

        Try
            cn.Open()
            cmd.CommandType = CommandType.StoredProcedure
            If Not includeReturnValueParameter Then
                cmd.Parameters.RemoveAt(0)
            End If
            discoveredParameters = New OracleParameter(cmd.Parameters.Count - 1) {}
            cmd.Parameters.CopyTo(discoveredParameters, 0)
        Finally
            cmd.Dispose()
            cn.Close()
            cn.Dispose()
        End Try

        Return discoveredParameters

    End Function

    Private Shared Function CloneParameters(ByVal originalParameters() As OracleParameter) As OracleParameter()
        Dim i As Short
        Dim j As Short = CType(originalParameters.Length - 1, Short)
        Dim clonedParameters(j) As OracleParameter

        For i = 0 To j
            clonedParameters(i) = CType(CType(originalParameters(i), ICloneable).Clone, OracleParameter)
        Next

        Return clonedParameters
    End Function 'CloneParameters



#End Region

#Region "caching functions"

    ' add parameter array to the cache
    ' Parameters
    ' -connectionString - a valid connection string for a OracleConnection 
    ' -commandText - the stored procedure name or T-Oracle command 
    ' -commandParameters - an array of OracleParamters to be cached 
    Public Shared Sub CacheParameterSet(ByVal connectionString As String, _
                                        ByVal commandText As String, _
                                        ByVal ParamArray commandParameters() As OracleParameter)
        Dim hashKey As String = connectionString + ":" + commandText

        paramCache(hashKey) = commandParameters
    End Sub 'CacheParameterSet

    ' retrieve a parameter array from the cache
    ' Parameters:
    ' -connectionString - a valid connection string for a OracleConnection 
    ' -commandText - the stored procedure name or T-Oracle command 
    ' Returns: an array of OracleParamters 
    Public Shared Function GetCachedParameterSet(ByVal connectionString As String, ByVal commandText As String) As OracleParameter()
        Dim hashKey As String = connectionString + ":" + commandText
        Dim cachedParameters As OracleParameter() = CType(paramCache(hashKey), OracleParameter())

        If cachedParameters Is Nothing Then
            Return Nothing
        Else
            Return CloneParameters(cachedParameters)
        End If
    End Function 'GetCachedParameterSet

#End Region

#Region "Parameter Discovery Functions"
    ' Retrieves the set of OracleParameters appropriate for the stored procedure
    ' 
    ' This method will query the database for this information, and then store it in a cache for future requests.
    ' Parameters:
    ' -connectionString - a valid connection string for a OracleConnection 
    ' -spName - the name of the stored procedure 
    ' Returns: an array of OracleParameters
    Public Overloads Shared Function GetSpParameterSet(ByVal connectionString As String, ByVal spName As String) As OracleParameter()
        Return GetSpParameterSet(connectionString, spName, False)
    End Function 'GetSpParameterSet 

    ' Retrieves the set of OracleParameters appropriate for the stored procedure
    ' 
    ' This method will query the database for this information, and then store it in a cache for future requests.
    ' Parameters:
    ' -connectionString - a valid connection string for a OracleConnection
    ' -spName - the name of the stored procedure 
    ' -includeReturnValueParameter - a bool value indicating whether the return value parameter should be included in the results 
    ' Returns: an array of OracleParameters 
    Public Overloads Shared Function GetSpParameterSet(ByVal connectionString As String, _
                                                       ByVal spName As String, _
                                                       ByVal includeReturnValueParameter As Boolean) As OracleParameter()

        Dim cachedParameters() As OracleParameter
        Dim hashKey As String

        Dim str As String
        'IIf(includeReturnValueParameter = True, ":include ReturnValue Parameter", ""
        If includeReturnValueParameter = True Then
            str = ":include ReturnValue Parameter"
        Else
            str = ""
        End If

        hashKey = connectionString + ":" + spName + str

        cachedParameters = CType(paramCache(hashKey), OracleParameter())

        If (cachedParameters Is Nothing) Then
            paramCache(hashKey) = DiscoverSpParameterSet(connectionString, spName, includeReturnValueParameter)
            cachedParameters = CType(paramCache(hashKey), OracleParameter())

        End If

        Return CloneParameters(cachedParameters)

    End Function 'GetSpParameterSet
#End Region

End Class 'OracleHelperParameterCache 

