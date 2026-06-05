using Office.Data.Sgd;
using Office.Model.Sgd;
using Office.Utility.Bussines;
using Office.Utility.Global;
using Oracle.ManagedDataAccess.Client;

namespace Office.Bussines.Sgd
{
    public class AnexoBussines : OracleBaseBussines
    {
        private AnexoData data;

        public List<AnexoModel> GetAllByRemito(AnexoModel c)
        {
            List<AnexoModel> r = new List<AnexoModel>();
            OracleConnection cn = new OracleConnection(EquemaMtdRead);
            OracleDataReader dr = null;
            try
            {
                dr = data.GetAllByRemito(cn, c);
                while (dr.Read())
                {
                    AnexoModel i = new AnexoModel();
                    i.NUANEXO = dr["NuAnexo"].Text();
                    i.BLDOCUMENTO = (byte[])dr["BlobDocumento"];
                    r.Add(i);
                    //     SELECT docu.nu_ann NuAnioDocumento,
                    //docu.nu_emi NuEmisionDocumento,
                    //Depe.co_dependencia CoDependenciaEmite,
                    //Depe.de_dependencia TxDependenciaEmite,
                    //anexo.nu_ane NuAnexo,
                    //anexo.bl_doc BlobDocumento
                }
                return r;
            }
            finally
            {
                CerrarDr(cn, dr);
            }
        }

        //public List<AnexoModel> GetAllByRemito(AnexoModel c)
        //{
        //    List<AnexoModel> r = new List<AnexoModel>();
        //    OracleConnection cn = new OracleConnection(EquemaMtdRead);
        //    OracleDataReader dr = null;
        //    try
        //    {
        //        dr = data.GetAllByRemito(cn, c);
        //        while (dr.Read())
        //        {
        //            AnexoModel i = new AnexoModel();
        //            i.NUANEXO = dr["NUANEXO"].Text();
        //            i.BLDOCUMENTO = (byte[])dr["BLDOCUMENTO"];
        //            r.Add(i);
        //        }
        //        return r;
        //    }
        //    finally
        //    {
        //        CerrarDr(cn, dr);
        //    }
        //}

        public AnexoBussines() { data = new AnexoData(); }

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