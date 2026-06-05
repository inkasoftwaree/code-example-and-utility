using Eleccion.Utility.Global;
using Oracle.ManagedDataAccess.Client;
using System.Data;

namespace Eleccion.Utility.Base
{
    public interface IEntity
    {
        OracleDataReader ObtenerDR(OracleConnection cn, string nombreSP, params OracleParameter[] parametros);

        OracleDataReader ObtenerDR(OracleConnection cn, string sql);

        //DataTable ObtenerDT(string nombreSP, params OracleParameter[] parametros);

        int EjecutarQR(string nombreSP, params OracleParameter[] parametros);
        void ExecDdl(OracleConnection cn, string sql);
    }



    public class OracleEntity : IEntity, IDisposable
    {





        private string EsquemaDefault = "";
        // <AutoComplete()> _
        public OracleDataReader ObtenerDR(OracleConnection? cn, string nombreSP, params OracleParameter[] parametros)
        {
            try
            {
                var result = OracleHelper.ExecuteReader(cn, CommandType.StoredProcedure, nombreSP, parametros);
                return result;
            }
            catch (OracleException ex)
            {
                ex.Data.Add("TIPO_ERROR", "EN BASE DE DATOS");
                throw ex;
            }
            catch (Exception e)
            {
                e.Data.Add("TIPO_ERROR", "EN CODIGO CAPA DE DATOS");
                e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP);
                throw e;
            }
        }

        public OracleDataReader ObtenerDR(OracleConnection cn, string sql)
        {


            //OracleConfiguration.OracleDataSources.Add("orcl", "(DESCRIPTION=(ADDRESS=(PROTOCOL=TCP)(HOST=<hostname or IP>)(PORT=1521))(CONNECT_DATA=(SERVICE_NAME=<service name>)(SERVER=dedicated)))");


            try
            {
                var result = OracleHelper.ExecuteReader(cn, CommandType.Text, sql);
                return result;
            }
            catch (OracleException ex)
            {
                ex.Data.Add("TIPO_ERROR", "EN BASE DE DATOS");
                //ex.Data.Add("BD_CONSULTA_ORIGEN", Funciones.GET_SENTENCIA_SQL(nombreSP, parametros));
                throw ex;
            }
            catch (Exception e)
            {
                e.Data.Add("TIPO_ERROR", "EN CODIGO CAPA DE DATOS");
                e.Data.Add("BD_CONSULTA_ORIGEN", "Text");
                throw e;
            }
        }

        // <AutoComplete()> _
        //public DataTable ObtenerDT(string nombreSP, params OracleParameter[] parametros)
        //{
        //    var cn = new OracleConnection(TX_CONEXION);
        //    try
        //    {
        //        var result = Oracle_Helper.ExecuteDataTable(cn, CommandType.StoredProcedure, nombreSP, parametros);
        //        return result;
        //    }
        //    catch (OracleException ex)
        //    {
        //        ex.Data.Add("BD_ERROR", ex.Number);
        //        ex.Data.Add("BD_CONSULTA_ORIGEN", Funciones.GET_SENTENCIA_SQL(nombreSP, parametros));
        //        throw ex;
        //    }
        //    catch (Exception e)
        //    {
        //        e.Data.Add("DA_ERROR", e.Message);
        //        e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP);
        //        throw e;
        //    }
        //    finally
        //    {
        //        cn.Close();
        //        cn.Dispose();
        //        cn = null;
        //    }
        //}

        public int EjecutarQR(string nombreSP, params OracleParameter[] parametros)
        {
            var cn = new OracleConnection(EsquemaDefault);
            try
            {
                int result = OracleHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, nombreSP, parametros);
                return result;
            }
            catch (OracleException ex)
            {
                ex.Data.Add("BD_ERROR", ex.Number);
                throw ex;
            }
            catch (Exception e)
            {
                e.Data.Add("DA_ERROR", e.Message);
                e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP);
                throw e;
            }
            finally
            {
                cn.Close();
                cn.Dispose();
                cn = null;
            }
        }


        public int ExecDdl(OracleConnection cn, string nombreSP, params OracleParameter[] parametros) // Implements IEntity.EjecutarQR
        {
            try
            {
                int result = OracleHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, nombreSP, parametros);
                return result;
            }
            catch (OracleException ex)
            {
                ex.Data.Add("BD_ERROR", ex.Number);
                throw ex;
            }
            catch (Exception e)
            {
                e.Data.Add("DA_ERROR", e.Message);
                e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP);
                throw e;
            }
        }
        public void ExecDdl(OracleConnection cn, string sql)
        {
            try
            {
                OracleHelper.ExecuteNonQuery(cn, CommandType.Text, sql);
            }
            catch (OracleException ex)
            {
                ex.Data.Add("TIPO_ERROR", "EN BASE DE DATOS");
                //ex.Data.Add("BD_CONSULTA_ORIGEN", Funciones.GET_SENTENCIA_SQL(nombreSP, parametros));
                throw ex;
            }
            catch (Exception e)
            {
                e.Data.Add("TIPO_ERROR", "EN CODIGO CAPA DE DATOS");
                e.Data.Add("BD_CONSULTA_ORIGEN", "Text");
                throw e;
            }
        }

        public OracleEntity()
        {
            EsquemaDefault = Cripto.Cn(Enu.Bd.Esquema.Default, Enu.Bd.Key);
        }

        private bool disposedValue = false;

        protected virtual void Dispose(bool disposing)
        {
            if (!disposedValue)
            {
                if (disposing)
                {
                }
                EsquemaDefault = null;
            }
            disposedValue = true;
        }

        // Visual Basic agregó este código para implementar correctamente el modelo descartable.
        public void Dispose()
        {
            // No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
            Dispose(true);
            GC.SuppressFinalize(this);
        }

    }

}
