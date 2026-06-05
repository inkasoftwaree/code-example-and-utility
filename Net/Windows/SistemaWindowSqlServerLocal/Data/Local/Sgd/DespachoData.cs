using Microsoft.Data.SqlClient;
using Office.Model.Local.Sgd;
using Office.Utility.DataAccess;
using System.Data;

namespace Office.Data.Local.Sgd
{
    public class DespachoData : SqlBaseData
    {
        public SqlDataReader Delete(SqlConnection cn, DespachoCabModel c)
        {
            SqlParameter[] arrParam = new SqlParameter[2];
            arrParam[0] = new SqlParameter("FeDespacho", SqlDbType.Char);
            arrParam[0].Size = 8;
            arrParam[0].Value = c.FeDespacho;
            arrParam[1] = new SqlParameter("IdEntrega", SqlDbType.Int);
            arrParam[1].Value = c.IdEntrega;
            return SqlHelper.ObtenerDR(cn, "Sgd.Usp_Despacho_Delete", arrParam);
        }
        //@FeDespacho CHAR(8),
        //  @IdEntrega INT

    }


}