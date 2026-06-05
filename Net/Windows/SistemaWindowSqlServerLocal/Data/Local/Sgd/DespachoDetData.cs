using Microsoft.Data.SqlClient;
using Office.Model.Local.Sgd;
using Office.Utility.DataAccess;
using System.Data;

namespace Office.Data.Local.Sgd
{
    public class DespachoDetData : SqlBaseData
    {
        public SqlDataReader Insert(SqlConnection cn, DespachoDetModel c)
        {
            SqlParameter[] arrParam = new SqlParameter[5];
            arrParam[0] = new SqlParameter("IdDespachoDet", SqlDbType.Int);
            arrParam[0].Value = c.IdDespachoDet;
            arrParam[1] = new SqlParameter("IdDespachoCab", SqlDbType.Int);
            arrParam[1].Value = c.IdDespachoCab;
            arrParam[2] = new SqlParameter("NuAnioDocumento", SqlDbType.Char); arrParam[2].Size = 4;
            arrParam[2].Value = c.NuAnioDocumento;
            arrParam[3] = new SqlParameter("NuEmisionDocumento", SqlDbType.VarChar); arrParam[3].Size = 10;
            arrParam[3].Value = c.NuEmisionDocumento;
            arrParam[4] = new SqlParameter("FeEmision", SqlDbType.Char); arrParam[4].Size = 14;
            arrParam[4].Value = c.FeEmision;
            return SqlHelper.ObtenerDR(cn, "Sgd.Usp_DespachoDet_Insert", arrParam);
        }
    //    @NuAnioDocumento Char(4),
    //@NuEmisionDocumento NVARCHAR(10)
        public SqlDataReader GetByDespacho(SqlConnection cn, DespachoDetModel c)
        {
            SqlParameter[] arrParam = new SqlParameter[2];
            arrParam[0] = new SqlParameter("NuAnioDocumento", SqlDbType.Char); ; arrParam[0].Size = 4;
            arrParam[0].Value = c.NuAnioDocumento;
            arrParam[1] = new SqlParameter("NuEmisionDocumento", SqlDbType.VarChar); arrParam[1].Size = 10;
            arrParam[1].Value = c.NuEmisionDocumento;
            return SqlHelper.ObtenerDR(cn, "Sgd.Usp_DespachoDet_GetByDespacho", arrParam);
        }


    }


}