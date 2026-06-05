using Microsoft.Data.SqlClient;
using Office.Data.Local.Sgd;
using Office.Model.Local.Sgd;
using Office.Utility.Bussines;
using Office.Utility.Global;

namespace Office.Bussines.Local.Sgd
{
    public class DespachoCabBussines : SqlBaseBussines
    {
        private DespachoCabData data;


        public int? Insert(DespachoCabModel c)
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

        public DespachoCabModel GetByDespacho(DespachoCabModel c)
        {
            DespachoCabModel i = null;
            SqlConnection cn = new SqlConnection(Local);
            SqlDataReader dr = null;
            try
            {
                dr = data.GetByDespacho(cn, c);
                if (dr.Read())
                {
                    i = new();
                    i.IdDespachoCab = dr["IdDespachoCab"].Num();
                    i.FeDespacho = dr["FeDespacho"].Text();
                    i.IdEntrega = dr["IdEntrega"].Num();
                }
                return i;
            }
            finally
            {
                CerrarDr(cn, dr);
            }
        }

        public DespachoCabBussines() { data = new DespachoCabData(); }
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