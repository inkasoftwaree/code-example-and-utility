using Oracle.ManagedDataAccess.Client;
using System.Collections;
using System.Data;

namespace Office.Utility.DataAccess
{

    // The OracleHelper class is intended to encapsulate high performance, scalable best practices for 
    // common uses of OracleClient.

    public sealed class OracleHelper
    {
        private OracleHelper()
        {
        }
        private static void AttachParameters(OracleCommand command, OracleParameter[] commandParameters)
        {
            //OracleParameter p;
            foreach (OracleParameter p in commandParameters)
            {
                if ((int)p.Direction == (int)ParameterDirection.InputOutput & p.Value == null)
                    p.Value = null;
                command.Parameters.Add(p);
            }
        }

        private static void AssignParameterValues(OracleParameter[] commandParameters, object[] parameterValues)
        {
            short i;
            short j;
            if (commandParameters == null & parameterValues == null)
                return;

            if (commandParameters.Length != parameterValues.Length)
                throw new ArgumentException("Parameter count does not match Parameter Value count.");

            j = (short)(commandParameters.Length - 1);
            var loopTo = j;
            for (i = 0; i <= loopTo; i++)
                commandParameters[i].Value = parameterValues[i];
        }

        private static void PrepareCommand(OracleCommand command, OracleConnection connection, OracleTransaction transaction, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if ((int)connection.State != (int)ConnectionState.Open)
                connection.Open();

            command.Connection = connection;
            command.CommandText = commandText;

            if (!(transaction == null))
                command.Transaction.Connection.BeginTransaction();

            command.CommandType = commandType;

            if (!(commandParameters == null))
                AttachParameters(command, commandParameters);

            return;
        } // PrepareCommand


        // Public Overloads Shared Function ExecuteNonQuery(ByVal connectionString As String, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String) As Integer
        // 'pass through the call providing null for the set of OracleParameters
        // Return ExecuteNonQuery(connectionString, commandType, commandText, CType(Nothing, OracleParameter()))
        // End Function 'ExecuteNonQuery


        // Public Overloads Shared Function ExecuteNonQuery(ByVal connectionString As String, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String, _
        // ByVal ParamArray commandParameters() As OracleParameter) As Integer
        // 'create & open a OracleConnection, and dispose of it after we are done.
        // Dim cn As New OracleConnection(connectionString)
        // Try
        // cn.Open()

        // 'call the overload that takes a connection in place of the connection string
        // Return ExecuteNonQuery(cn, commandType, commandText, commandParameters)
        // Finally
        // cn.Dispose()
        // End Try
        // End Function

        // Public Overloads Shared Function ExecuteNonQuery(ByVal connectionString As String, _
        // ByVal spName As String, _
        // ByVal ParamArray parameterValues() As Object) As Integer
        // Dim commandParameters As OracleParameter()

        // If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
        // commandParameters = OracleHelperParameterCache.GetSpParameterSet(connectionString, spName)
        // AssignParameterValues(commandParameters, parameterValues)
        // Return ExecuteNonQuery(connectionString, CommandType.StoredProcedure, spName, commandParameters)
        // Else
        // Return ExecuteNonQuery(connectionString, CommandType.StoredProcedure, spName)
        // End If
        // End Function
        public new static int ExecuteNonQuery(OracleConnection connection, CommandType commandType, string commandText)
        {
            return ExecuteNonQuery(connection, commandType, commandText, null);
        }
        public new static int ExecuteNonQuery(OracleConnection connection, CommandType commandType, string commandText, params OracleParameter[] commandParameters)
        {
            var cmd = new OracleCommand();
            int retval;
            PrepareCommand(cmd, connection, null, commandType, commandText, commandParameters);
            retval = cmd.ExecuteNonQuery();
            cmd.Parameters.Clear();
            return retval;
        }
        // Public Overloads Shared Function ExecuteNonQuery(ByVal connection As OracleConnection, _
        // ByVal spName As String, _
        // ByVal ParamArray parameterValues() As Object) As Integer
        // Dim commandParameters As OracleParameter()
        // If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
        // commandParameters = OracleHelperParameterCache.GetSpParameterSet(connection.ConnectionString, spName)
        // AssignParameterValues(commandParameters, parameterValues)
        // Return ExecuteNonQuery(connection, CommandType.StoredProcedure, spName, commandParameters)
        // Else
        // Return ExecuteNonQuery(connection, CommandType.StoredProcedure, spName)
        // End If
        // End Function
        // Public Overloads Shared Function ExecuteNonQuery(ByVal transaction As OracleTransaction, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String) As Integer
        // Return ExecuteNonQuery(transaction, commandType, commandText, CType(Nothing, OracleParameter()))
        // End Function
        // Public Overloads Shared Function ExecuteNonQuery(ByVal transaction As OracleTransaction, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String, _
        // ByVal ParamArray commandParameters() As OracleParameter) As Integer
        // Dim cmd As New OracleCommand
        // Dim retval As Integer
        // PrepareCommand(cmd, transaction.Connection, transaction, commandType, commandText, commandParameters)
        // retval = cmd.ExecuteNonQuery()
        // cmd.Parameters.Clear()
        // Return retval
        // End Function
        // Public Overloads Shared Function ExecuteNonQuery(ByVal transaction As OracleTransaction, _
        // ByVal spName As String, _
        // ByVal ParamArray parameterValues() As Object) As Integer
        // Dim commandParameters As OracleParameter()

        // 'if we receive parameter values, we need to figure out where they go
        // If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
        // 'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
        // commandParameters = OracleHelperParameterCache.GetSpParameterSet(transaction.Connection.ConnectionString, spName)

        // 'assign the provided values to these parameters based on parameter order
        // AssignParameterValues(commandParameters, parameterValues)

        // 'call the overload that takes an array of OracleParameters
        // Return ExecuteNonQuery(transaction, CommandType.StoredProcedure, spName, commandParameters)
        // 'otherwise we can just call the SP without params
        // Else
        // Return ExecuteNonQuery(transaction, CommandType.StoredProcedure, spName)
        // End If
        // End Function 'ExecuteNonQuery


        // Public Overloads Shared Function ExecuteDataset(ByVal connectionString As String, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String) As DataSet
        // Return ExecuteDataset(connectionString, commandType, commandText, CType(Nothing, OracleParameter()))
        // End Function
        // Public Overloads Shared Function ExecuteDataset(ByVal connectionString As String, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String, _
        // ByVal ParamArray commandParameters() As OracleParameter) As DataSet
        // Dim cn As New OracleConnection(connectionString)
        // Try
        // cn.Open()
        // Return ExecuteDataset(cn, commandType, commandText, commandParameters)
        // Finally
        // cn.Close()
        // cn.Dispose()
        // End Try
        // End Function

        // Public Overloads Shared Function ExecuteDataset(ByVal connectionString As String, _
        // ByVal spName As String, _
        // ByVal ParamArray parameterValues() As Object) As DataSet

        // Dim commandParameters As OracleParameter()
        // If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
        // commandParameters = OracleHelperParameterCache.GetSpParameterSet(connectionString, spName)
        // AssignParameterValues(commandParameters, parameterValues)
        // Return ExecuteDataset(connectionString, CommandType.StoredProcedure, spName, commandParameters)
        // Else
        // Return ExecuteDataset(connectionString, CommandType.StoredProcedure, spName)
        // End If
        // End Function
        // Public Overloads Shared Function ExecuteDataset(ByVal connection As OracleConnection, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String) As DataSet
        // Return ExecuteDataset(connection, commandType, commandText, CType(Nothing, OracleParameter()))
        // End Function 
        // Public Overloads Shared Function ExecuteDataset(ByVal connection As OracleConnection, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String, _
        // ByVal ParamArray commandParameters() As OracleParameter) As DataSet

        // 'create a command and prepare it for execution
        // Dim cmd As New OracleCommand
        // Dim ds As New DataSet
        // Dim da As OracleDataAdapter

        // PrepareCommand(cmd, connection, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters)

        // 'create the DataAdapter & DataSet
        // da = New OracleDataAdapter(cmd)

        // 'fill the DataSet using default values for DataTable names, etc.
        // da.Fill(ds)

        // 'detach the OracleParameters from the command object, so they can be used again
        // cmd.Parameters.Clear()

        // 'return the dataset
        // Return ds

        // End Function 'ExecuteDataset
        // Public Overloads Shared Function ExecuteDataTable(ByVal connectionString As String, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String, _
        // ByVal ParamArray commandParameters() As OracleParameter) As DataTable
        // Dim cn As New OracleConnection(connectionString)
        // Try
        // cn.Open()
        // Return ExecuteDataTable(cn, commandType, commandText, commandParameters)
        // Finally
        // cn.Close()
        // cn.Dispose()
        // End Try
        // End Function
        public new static DataTable ExecuteDataTable(OracleConnection connection, CommandType commandType, string commandText, params OracleParameter[] commandParameters)
        {

            // create a command and prepare it for execution
            var cmd = new OracleCommand();
            var dt = new DataTable();
            OracleDataAdapter da;

            PrepareCommand(cmd, connection, null, commandType, commandText, commandParameters);

            // create the DataAdapter & DataSet
            da = new OracleDataAdapter(cmd);

            // fill the DataSet using default values for DataTable names, etc.
            da.Fill(dt);

            // detach the OracleParameters from the command object, so they can be used again
            cmd.Parameters.Clear();

            // return the dataset
            return dt;
        } // ExecuteDataTable



        // Execute a stored procedure via a OracleCommand (that returns a resultset) against the specified OracleConnection 
        // using the provided parameter values.  This method will discover the parameters for the 
        // stored procedure, and assign the values based on parameter order.
        // This method provides no access to output parameters or the stored procedure's return value parameter.
        // e.g.:  
        // Dim ds As Dataset = ExecuteDataset(conn, "GetOrders", 24, 36)
        // Parameters:
        // -connection - a valid OracleConnection
        // -spName - the name of the stored procedure
        // -parameterValues - an array of objects to be assigned as the input values of the stored procedure
        // Returns: a dataset containing the resultset generated by the command
        // Public Overloads Shared Function ExecuteDataset(ByVal connection As OracleConnection, _
        // ByVal spName As String, _
        // ByVal ParamArray parameterValues() As Object) As DataSet
        // 'Return ExecuteDataset(connection, spName, parameterValues)
        // Dim commandParameters As OracleParameter()

        // 'if we receive parameter values, we need to figure out where they go
        // If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
        // 'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
        // commandParameters = OracleHelperParameterCache.GetSpParameterSet(connection.ConnectionString, spName)

        // 'assign the provided values to these parameters based on parameter order
        // AssignParameterValues(commandParameters, parameterValues)

        // 'call the overload that takes an array of OracleParameters
        // Return ExecuteDataset(connection, CommandType.StoredProcedure, spName, commandParameters)
        // 'otherwise we can just call the SP without params
        // Else
        // Return ExecuteDataset(connection, CommandType.StoredProcedure, spName)
        // End If

        // End Function 'ExecuteDataset


        // Execute a OracleCommand (that returns a resultset and takes no parameters) against the provided OracleTransaction. 
        // e.g.:  
        // Dim ds As Dataset = ExecuteDataset(trans, CommandType.StoredProcedure, "GetOrders")
        // Parameters
        // -transaction - a valid OracleTransaction
        // -commandType - the CommandType (stored procedure, text, etc.)
        // -commandText - the stored procedure name or T-Oracle command
        // Returns: a dataset containing the resultset generated by the command
        // Public Overloads Shared Function ExecuteDataset(ByVal transaction As OracleTransaction, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String) As DataSet
        // 'pass through the call providing null for the set of OracleParameters
        // Return ExecuteDataset(transaction, commandType, commandText, CType(Nothing, OracleParameter()))
        // End Function 'ExecuteDataset

        // Execute a OracleCommand (that returns a resultset) against the specified OracleTransaction
        // using the provided parameters.
        // e.g.:  
        // Dim ds As Dataset = ExecuteDataset(trans, CommandType.StoredProcedure, "GetOrders", new OracleParameter("@prodid", 24))
        // Parameters
        // -transaction - a valid OracleTransaction 
        // -commandType - the CommandType (stored procedure, text, etc.)
        // -commandText - the stored procedure name or T-Oracle command
        // -commandParameters - an array of OracleParamters used to execute the command
        // Returns: a dataset containing the resultset generated by the command
        // Public Overloads Shared Function ExecuteDataset(ByVal transaction As OracleTransaction, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String, _
        // ByVal ParamArray commandParameters() As OracleParameter) As DataSet
        // 'create a command and prepare it for execution
        // Dim cmd As New OracleCommand
        // Dim ds As New DataSet
        // Dim da As OracleDataAdapter

        // PrepareCommand(cmd, transaction.Connection, transaction, commandType, commandText, commandParameters)

        // 'create the DataAdapter & DataSet
        // da = New OracleDataAdapter(cmd)

        // 'fill the DataSet using default values for DataTable names, etc.
        // da.Fill(ds)

        // 'detach the OracleParameters from the command object, so they can be used again
        // cmd.Parameters.Clear()

        // 'return the dataset
        // Return ds
        // End Function 'ExecuteDataset

        // Execute a stored procedure via a OracleCommand (that returns a resultset) against the specified
        // OracleTransaction using the provided parameter values.  This method will discover the parameters for the 
        // stored procedure, and assign the values based on parameter order.
        // This method provides no access to output parameters or the stored procedure's return value parameter.
        // e.g.:  
        // Dim ds As Dataset = ExecuteDataset(trans, "GetOrders", 24, 36)
        // Parameters:
        // -transaction - a valid OracleTransaction 
        // -spName - the name of the stored procedure
        // -parameterValues - an array of objects to be assigned as the input values of the stored procedure
        // Returns: a dataset containing the resultset generated by the command
        // Public Overloads Shared Function ExecuteDataset(ByVal transaction As OracleTransaction, _
        // ByVal spName As String, _
        // ByVal ParamArray parameterValues() As Object) As DataSet
        // Dim commandParameters As OracleParameter()

        // 'if we receive parameter values, we need to figure out where they go
        // If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
        // 'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
        // commandParameters = OracleHelperParameterCache.GetSpParameterSet(transaction.Connection.ConnectionString, spName)

        // 'assign the provided values to these parameters based on parameter order
        // AssignParameterValues(commandParameters, parameterValues)

        // 'call the overload that takes an array of OracleParameters
        // Return ExecuteDataset(transaction, CommandType.StoredProcedure, spName, commandParameters)
        // 'otherwise we can just call the SP without params
        // Else
        // Return ExecuteDataset(transaction, CommandType.StoredProcedure, spName)
        // End If
        // End Function 'ExecuteDataset


        // this enum is used to indicate whether the connection was provided by the caller, or created by OracleHelper, so that
        // we can set the appropriate CommandBehavior when calling ExecuteReader()
        private enum OracleConnectionOwnership
        {
            // Connection is owned and managed by OracleHelper
            Internal,
            // Connection is owned and managed by the caller
            External
        } // OracleConnectionOwnership

        // Create and prepare a OracleCommand, and call ExecuteReader with the appropriate CommandBehavior.
        // If we created and opened the connection, we want the connection to be closed when the DataReader is closed.
        // If the caller provided the connection, we want to leave it to them to manage.
        // Parameters:
        // -connection - a valid OracleConnection, on which to execute this command 
        // -transaction - a valid OracleTransaction, or 'null' 
        // -commandType - the CommandType (stored procedure, text, etc.) 
        // -commandText - the stored procedure name or T-Oracle command 
        // -commandParameters - an array of OracleParameters to be associated with the command or 'null' if no parameters are required 
        // -connectionOwnership - indicates whether the connection parameter was provided by the caller, or created by OracleHelper 
        // Returns: OracleDataReader containing the results of the command 
        private new static OracleDataReader ExecuteReader(OracleConnection connection, OracleTransaction transaction, CommandType commandType, string commandText, OracleParameter[] commandParameters, OracleConnectionOwnership connectionOwnership)
        {
            // create a command and prepare it for execution
            var cmd = new OracleCommand();
            // create a reader
            OracleDataReader dr;

            PrepareCommand(cmd, connection, transaction, commandType, commandText, commandParameters);

            // call ExecuteReader with the appropriate CommandBehavior
            if ((int)connectionOwnership == (int)OracleConnectionOwnership.External)
                dr = cmd.ExecuteReader();
            else
                dr = cmd.ExecuteReader(CommandBehavior.CloseConnection);

            // detach the OracleParameters from the command object, so they can be used again
            cmd.Parameters.Clear();

            return dr;
        } // ExecuteReader

        // Execute a OracleCommand (that returns a resultset and takes no parameters) against the database specified in 
        // the connection string. 
        // e.g.:  
        // Dim dr As OracleDataReader = ExecuteReader(connString, CommandType.StoredProcedure, "GetOrders")
        // Parameters:
        // -connectionString - a valid connection string for a OracleConnection 
        // -commandType - the CommandType (stored procedure, text, etc.) 
        // -commandText - the stored procedure name or T-Oracle command 
        // Returns: a OracleDataReader containing the resultset generated by the command 
        // Public Overloads Shared Function ExecuteReader(ByVal connectionString As String, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String) As OracleDataReader
        // 'pass through the call providing null for the set of OracleParameters
        // Return ExecuteReader(connectionString, commandType, commandText, CType(Nothing, OracleParameter()))
        // End Function 'ExecuteReader

        // Public Overloads Shared Function ExecuteReader(ByVal connectionString As String, _
        // ByVal commandType As CommandType, _
        // ByVal commandText As String, _
        // ByVal ParamArray commandParameters() As OracleParameter) As OracleDataReader
        // 'create & open a OracleConnection
        // Dim cn As New OracleConnection(connectionString)
        // cn.Open()

        // Try
        // 'call the private overload that takes an internally owned connection in place of the connection string
        // Return ExecuteReader(cn, CType(Nothing, OracleTransaction), commandType, commandText, commandParameters, OracleConnectionOwnership.Internal)
        // Catch EX As Exception
        // Throw EX
        // 'if we fail to return the OracleDatReader, we need to close the connection ourselves
        // Finally
        // cn.Dispose()
        // End Try
        // End Function 'ExecuteReader


        // Public Overloads Shared Function ExecuteReader(ByVal connectionString As String, _
        // ByVal spName As String, _
        // ByVal ParamArray parameterValues() As Object) As OracleDataReader
        // Dim commandParameters As OracleParameter()

        // 'if we receive parameter values, we need to figure out where they go
        // If Not (parameterValues Is Nothing) And parameterValues.Length > 0 Then
        // 'pull the parameters for this stored procedure from the parameter cache (or discover them & populate the cache)
        // commandParameters = OracleHelperParameterCache.GetSpParameterSet(connectionString, spName)

        // 'assign the provided values to these parameters based on parameter order
        // AssignParameterValues(commandParameters, parameterValues)

        // 'call the overload that takes an array of OracleParameters
        // Return ExecuteReader(connectionString, CommandType.StoredProcedure, spName, commandParameters)
        // 'otherwise we can just call the SP without params
        // Else
        // Return ExecuteReader(connectionString, CommandType.StoredProcedure, spName)
        // End If
        // End Function 'ExecuteReader


        public new static OracleDataReader ExecuteReader(OracleConnection connection, CommandType commandType, string commandText)
        {
            return ExecuteReader(connection, commandType, commandText, null);
        } // ExecuteReader

        public new static OracleDataReader ExecuteReader(OracleConnection connection, CommandType commandType, string commandText, params OracleParameter[] commandParameters)
        {
            // pass through the call to private overload using a null transaction value
            return ExecuteReader(connection, null, commandType, commandText, commandParameters, OracleConnectionOwnership.External);
        } // ExecuteReader

        public new static OracleDataReader ExecuteReader(OracleConnection connection, string spName, params object[] parameterValues)
        {
            OracleParameter[] commandParameters;
            if (!(parameterValues == null) & parameterValues.Length > 0)
            {
                commandParameters = OracleHelperParameterCache.GetSpParameterSet(connection.ConnectionString, spName);
                AssignParameterValues(commandParameters, parameterValues);
                return ExecuteReader(connection, CommandType.StoredProcedure, spName, commandParameters);
            }
            else
                return ExecuteReader(connection, CommandType.StoredProcedure, spName);
        }

        public new static OracleDataReader ExecuteReader(OracleTransaction transaction, CommandType commandType, string commandText)
        {
            return ExecuteReader(transaction, commandType, commandText, null);
        }
        public new static OracleDataReader ExecuteReader(OracleTransaction transaction, CommandType commandType, string commandText, params OracleParameter[] commandParameters)
        {
            return ExecuteReader(transaction.Connection, transaction, commandType, commandText, commandParameters, OracleConnectionOwnership.External);
        }
        public new static OracleDataReader ExecuteReader(OracleTransaction transaction, string spName, params object[] parameterValues)
        {
            OracleParameter[] commandParameters;
            if (!(parameterValues == null) & parameterValues.Length > 0)
            {
                commandParameters = OracleHelperParameterCache.GetSpParameterSet(transaction.Connection.ConnectionString, spName);
                AssignParameterValues(commandParameters, parameterValues);
                return ExecuteReader(transaction, CommandType.StoredProcedure, spName, commandParameters);
            }
            else
                return ExecuteReader(transaction, CommandType.StoredProcedure, spName);
        } // ExecuteReader
    }

    public sealed class OracleHelperParameterCache
    {



        // Since this class provides only static methods, make the default constructor private to prevent 
        // instances from being created with "new OracleHelperParameterCache()".
        private OracleHelperParameterCache()
        {
        } // New 

        private static Hashtable paramCache = Hashtable.Synchronized(new Hashtable());

        // resolve at run time the appropriate set of OracleParameters for a stored procedure
        // Parameters:
        // - connectionString - a valid connection string for a OracleConnection
        // - spName - the name of the stored procedure
        // - includeReturnValueParameter - whether or not to include their return value parameter>
        // Returns: OracleParameter()
        private static OracleParameter[] DiscoverSpParameterSet(string connectionString, string spName, bool includeReturnValueParameter, params object[] parameterValues)
        {
            var cn = new OracleConnection(connectionString);
            var cmd = new OracleCommand(spName, cn);
            OracleParameter[] discoveredParameters;

            try
            {
                cn.Open();
                cmd.CommandType = CommandType.StoredProcedure;
                if (!includeReturnValueParameter)
                    cmd.Parameters.RemoveAt(0);
                discoveredParameters = new OracleParameter[cmd.Parameters.Count - 1 + 1];
                cmd.Parameters.CopyTo(discoveredParameters, 0);
            }
            finally
            {
                cmd.Dispose();
                cn.Close();
                cn.Dispose();
            }

            return discoveredParameters;
        }

        private static OracleParameter[] CloneParameters(OracleParameter[] originalParameters)
        {
            short i;
            short j = (short)(originalParameters.Length - 1);
            var clonedParameters = new OracleParameter[j + 1];
            var loopTo = j;
            for (i = 0; i <= loopTo; i++)
                clonedParameters[i] = (OracleParameter)originalParameters[i].Clone();

            return clonedParameters;
        } // CloneParameters





        // add parameter array to the cache
        // Parameters
        // -connectionString - a valid connection string for a OracleConnection 
        // -commandText - the stored procedure name or T-Oracle command 
        // -commandParameters - an array of OracleParamters to be cached 
        public static void CacheParameterSet(string connectionString, string commandText, params OracleParameter[] commandParameters)
        {
            string hashKey = connectionString + ":" + commandText;

            paramCache[hashKey] = commandParameters;
        } // CacheParameterSet

        // retrieve a parameter array from the cache
        // Parameters:
        // -connectionString - a valid connection string for a OracleConnection 
        // -commandText - the stored procedure name or T-Oracle command 
        // Returns: an array of OracleParamters 
        public static OracleParameter[] GetCachedParameterSet(string connectionString, string commandText)
        {
            string hashKey = connectionString + ":" + commandText;
            var cachedParameters = (OracleParameter[])paramCache[hashKey];

            if (cachedParameters == null)
                return null;
            else
                return CloneParameters(cachedParameters);
        } // GetCachedParameterSet


        // Retrieves the set of OracleParameters appropriate for the stored procedure
        // 
        // This method will query the database for this information, and then store it in a cache for future requests.
        // Parameters:
        // -connectionString - a valid connection string for a OracleConnection 
        // -spName - the name of the stored procedure 
        // Returns: an array of OracleParameters
        public new static OracleParameter[] GetSpParameterSet(string connectionString, string spName)
        {
            return GetSpParameterSet(connectionString, spName, false);
        } // GetSpParameterSet 

        // Retrieves the set of OracleParameters appropriate for the stored procedure
        // 
        // This method will query the database for this information, and then store it in a cache for future requests.
        // Parameters:
        // -connectionString - a valid connection string for a OracleConnection
        // -spName - the name of the stored procedure 
        // -includeReturnValueParameter - a bool value indicating whether the return value parameter should be included in the results 
        // Returns: an array of OracleParameters 
        public new static OracleParameter[] GetSpParameterSet(string connectionString, string spName, bool includeReturnValueParameter)
        {
            OracleParameter[] cachedParameters;
            string hashKey;

            string str;
            // IIf(includeReturnValueParameter = True, ":include ReturnValue Parameter", ""
            if (includeReturnValueParameter == true)
                str = ":include ReturnValue Parameter";
            else
                str = "";

            hashKey = connectionString + ":" + spName + str;

            cachedParameters = (OracleParameter[])paramCache[hashKey];

            if (cachedParameters == null)
            {
                paramCache[hashKey] = DiscoverSpParameterSet(connectionString, spName, includeReturnValueParameter);
                cachedParameters = (OracleParameter[])paramCache[hashKey];
            }

            return CloneParameters(cachedParameters);
        } // GetSpParameterSet
    } // OracleHelperParameterCache 
}
