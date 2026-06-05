using Office.Model.Sgd;
using Office.Utility.DataAccess;
using Oracle.ManagedDataAccess.Client;
using System.Data;

namespace Office.Data.Sgd
{
    public class AnexoData : OracleBaseData
    {
        public OracleDataReader GetAllByRemito(OracleConnection cn, AnexoModel c)
        {
            OracleParameter[] Pr = new OracleParameter[3];
            Pr[0] = new OracleParameter("p_nu_ann", OracleDbType.Char, ParameterDirection.Input); Pr[0].Size = 4;
            Pr[0].Value = c.NUANIODOCUMENTO;
            Pr[1] = new OracleParameter("p_nu_emi", OracleDbType.Varchar2, ParameterDirection.Input); Pr[1].Size = 10;
            Pr[1].Value = c.NUEMISIONDOCUMENTO;
            Pr[2] = new OracleParameter("cur_", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "IDOSGD.PKG_DOCUMENTO.PR_DNROP_ANEXOS", Pr);

            //string sql = $@"Select Anexo.NUANIODOCUMENTO, Anexo.NUEMISIONDOCUMENTO, Anexo.NUANEXO, Anexo.BLOBDOCUMENTO 
            //                    From IDOSGD.VWM_DNROP_ANEXOS @SGDROP_LINK Anexo
            //                Where Anexo.NUANIODOCUMENTO = '{c.NUANIODOCUMENTO}' And Anexo.NUEMISIONDOCUMENTO = '{c.NUEMISIONDOCUMENTO}'";
            //return OracleHelper.ObtenerDR(cn, sql);

            //        PROCEDURE PR_DNROP_ANEXOS(
            //   p_nu_ann IN   tdtv_destinos.nu_ann% TYPE,
            //    p_nu_emi IN   tdtv_destinos.nu_emi % TYPE,
            //    cur_ OUT  ref_cursor
            //) AS
        }
    }

}
