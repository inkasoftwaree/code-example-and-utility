using Microsoft.Data.SqlClient;
using Office.Model.Local.Sgd;
using Office.Utility.DataAccess;
using System.Data;

namespace Office.Data.Local.Sgd
{
    public class DespachoCabData : SqlBaseData
    {
        public SqlDataReader Insert(SqlConnection cn, DespachoCabModel c)
        {
            SqlParameter[] arrParam = new SqlParameter[3];
            arrParam[0] = new SqlParameter("IdDespachoCab", SqlDbType.Int);
            arrParam[0].Value = c.IdDespachoCab;
            arrParam[1] = new SqlParameter("FeDespacho", SqlDbType.VarChar);
            arrParam[1].Value = c.FeDespacho;
            arrParam[2] = new SqlParameter("IdEntrega", SqlDbType.Int);
            arrParam[2].Value = c.IdEntrega;
            return SqlHelper.ObtenerDR(cn, "Sgd.Usp_DespachoCab_Insert", arrParam);
        }


        public SqlDataReader GetByDespacho(SqlConnection cn, DespachoCabModel c)
        {
            SqlParameter[] arrParam = new SqlParameter[2];
            arrParam[0] = new SqlParameter("FeDespacho", SqlDbType.VarChar);
            arrParam[0].Value = c.FeDespacho;
            arrParam[1] = new SqlParameter("IdEntrega", SqlDbType.Int);
            arrParam[1].Value = c.IdEntrega;
            return SqlHelper.ObtenerDR(cn, "Sgd.Usp_DespachoCab_GetByDespacho", arrParam);
        }



    }


}