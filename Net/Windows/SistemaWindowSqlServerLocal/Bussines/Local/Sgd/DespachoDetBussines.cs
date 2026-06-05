using Microsoft.Data.SqlClient;
using Office.Data.Local.Sgd;
using Office.Model.Local.Sgd;
using Office.Utility.Bussines;
using Office.Utility.Global;

namespace Office.Bussines.Local.Sgd
{
    public class DespachoDetBussines : SqlBaseBussines
    {
        private DespachoDetData data;


        public int? Insert(DespachoDetModel c)
        {
            int? i = 0;
            SqlConnection cn = new SqlConnection(Local);
            SqlDataReader dr = null;
            try
            {
                dr = data.Insert(cn, c);
                if (dr.Read())
                {

                    i = dr[0].Num();

                }
                return i;
            }
            finally
            {
                CerrarDr(cn, dr);
            }
        }

        public DespachoDetModel GetByDespacho(DespachoDetModel c)
        {
            DespachoDetModel i = null;
            SqlConnection cn = new SqlConnection(Local);
            SqlDataReader dr = null;
            try
            {
                dr = data.GetByDespacho(cn, c);
                if (dr.Read())
                {
                    i = new();
                    i.IdDespachoDet = dr["IdDespachoDet"].Num();
                    i.IdDespachoCab = dr["IdDespachoCab"].Num();
                    i.NuAnioDocumento = dr["NuAnioDocumento"].Text();
                    i.NuEmisionDocumento = dr["NuEmisionDocumento"].Text();
                    i.FeEmision = dr["FeEmision"].Text();
                    //IdDespachoDet, IdDespachoCab, NuAnioDocumento, NuEmisionDocumento, FeEmision
                }
                return i;
            }
            finally
            {
                CerrarDr(cn, dr);
            }
        }


        public DespachoDetBussines() { data = new DespachoDetData(); }
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data.Dispose(); data = null;
            }
            disposed = true;
            base.Dispose(disposing);
        }
    }
}