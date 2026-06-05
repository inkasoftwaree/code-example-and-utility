using Microsoft.Data.SqlClient;
using Office.Data.Local.Sgd;
using Office.Model.Local.Sgd;
using Office.Utility.Bussines;
using Office.Utility.Global;

namespace Office.Bussines.Local.Sgd
{
    public class DespachoBussines : SqlBaseBussines
    {
        private DespachoData data;

        public int? Delete(DespachoCabModel c)
        {
            int? i = 0;
            SqlConnection cn = new SqlConnection(Local);
            SqlDataReader dr = null;
            try
            {
                dr = data.Delete(cn, c);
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

        public DespachoBussines() { data = new DespachoData(); }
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