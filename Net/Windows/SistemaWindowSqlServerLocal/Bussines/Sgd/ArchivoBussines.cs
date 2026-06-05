using Office.Data.Sgd;
using Office.Model.Sgd;
using Office.Utility.Bussines;
using Oracle.ManagedDataAccess.Client;

namespace Office.Bussines.Sgd
{
    public class ArchivoBussines : OracleBaseBussines
    {
        private ArchivoData data;

        public ArchivoModel GetByRemito(ArchivoModel c)
        {
            ArchivoModel i = null;
            OracleConnection cn = new OracleConnection(EquemaMtdRead);
            OracleDataReader dr = null;
            try
            {
                dr = data.GetByRemito(cn, c);
                if (dr.Read())
                {
                    i = new ArchivoModel();
                    i.BLDOCUMENTO = (byte[])dr["BLOBDOCUMENTO"];

                }
                return i;
            }
            finally
            {
                CerrarDr(cn, dr);
            }
        }


        public ArchivoBussines() { data = new ArchivoData(); }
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