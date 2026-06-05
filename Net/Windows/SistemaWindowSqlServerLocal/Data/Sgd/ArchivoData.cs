using Office.Model.Sgd;
using Office.Utility.DataAccess;
using Oracle.ManagedDataAccess.Client;
using System.Data;

namespace Office.Data.Sgd
{
    public class ArchivoData : OracleBaseData
    {
        public OracleDataReader GetByRemito(OracleConnection cn, ArchivoModel c)
        {

            OracleParameter[] Pr = new OracleParameter[3];
            Pr[0] = new OracleParameter("p_nu_ann", OracleDbType.Char, ParameterDirection.Input); Pr[0].Size = 4;
            Pr[0].Value = c.NUANIODOCUMENTO;
            Pr[1] = new OracleParameter("p_nu_emi", OracleDbType.Varchar2, ParameterDirection.Input); Pr[1].Size = 10;
            Pr[1].Value = c.NUEMISIONDOCUMENTO;
            Pr[2] = new OracleParameter("cur_", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "IDOSGD.PKG_DOCUMENTO.PR_DNROP_ARCHIVO_DOC", Pr);

            //string sql = $@"Select Archivo.NUANIODOCUMENTO, Archivo.NUEMISIONDOCUMENTO, Archivo.BLOBDOCUMENTO
            //    From IDOSGD.VWM_DNROP_ARCHIVO_DOC@SGDROP_LINK Archivo
            //    Where Archivo.NUANIODOCUMENTO = '{c.NUANIODOCUMENTO}' And Archivo.NUEMISIONDOCUMENTO = '{c.NUEMISIONDOCUMENTO}'";

            //return OracleHelper.ObtenerDR(cn, sql);
        }

    }

}