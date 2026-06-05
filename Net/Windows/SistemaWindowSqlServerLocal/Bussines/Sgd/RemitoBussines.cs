using Office.Data.Sgd;
using Office.Model.Sgd;
using Office.Utility.Bussines;
using Office.Utility.Global;
using Oracle.ManagedDataAccess.Client;

namespace Office.Bussines.Sgd
{
    public class RemitoBussines : OracleBaseBussines
    {
        private RemitoData data;

        public List<RemitoModel> GetAllByRemito(RemitoModel c)
        {
            List<RemitoModel> r = new List<RemitoModel>();
            OracleConnection cn = new OracleConnection(EquemaOrgPolV2Read);
            OracleDataReader dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    RemitoModel i = new RemitoModel();
                    i.NUTUPAPLAZO = dr["NUTUPAPLAZO"].Num();
                    i.NUCORRELATIVOEXPEDIENTE = dr["NUCORRELATIVOEXPEDIENTE"].Text();
                    i.NUANIODOCUMENTO = dr["NUANIODOCUMENTO"].Text();
                    i.NUEMISIONDOCUMENTO = dr["NUEMISIONDOCUMENTO"].Text();
                    i.TIPODOCUMENTO = dr["TIPODOCUMENTO"].Text();
                    i.FEEMISION = dr["FEEMISION"].Text();
                    i.FECREACION = dr["FECREACION"].Text();
                    i.FEMODIFICACION = dr["FEMODIFICACION"].Text();
                    i.FEARCHIVO = dr["FEARCHIVO"].Text();
                    i.IDEMISIONTIPO = dr["IDEMISIONTIPO"].Text();
                    i.TXEMISIONTIPO = dr["TXEMISIONTIPO"].Text();
                    i.TXEMISIONTIPODOCUMENTO = dr["TXEMISIONTIPODOCUMENTO"].Text();
                    i.TXEMISIONNUMERODOCUMENTO = dr["TXEMISIONNUMERODOCUMENTO"].Text();
                    i.TXEMISIONDEPENDENCIA = dr["TXEMISIONDEPENDENCIA"].Text();
                    i.TXEMISIONPROVEEDOR = dr["TXEMISIONPROVEEDOR"].Text();
                    i.TXEMISIONAPELLIDOPATERNO = dr["TXEMISIONAPELLIDOPATERNO"].Text();
                    i.TXEMISIONAPELLIDOMATERNO = dr["TXEMISIONAPELLIDOMATERNO"].Text();
                    i.TXEMISIONNOMBRE = dr["TXEMISIONNOMBRE"].Text();
                    i.IDTIPODOCUMENTO = dr["IDTIPODOCUMENTO"].Text();
                    i.NUDOCUMENTO = dr["NUDOCUMENTO"].Text();
                    i.TI_DES = dr["TI_DES"].Text();
                    i.CO_EMP_DES = dr["CO_EMP_DES"].Text();
                    i.TXASUNTO = dr["TXASUNTO"].Text();
                    i.NUEXPEDIENTE = dr["NUEXPEDIENTE"].Text();
                    i.EXISTE_DOC = dr["EXISTE_DOC"].Text();
                    i.EXISTE_ANEXO = dr["EXISTE_ANEXO"].Text();
                    i.NU_DES = dr["NU_DES"].Text();
                    i.CO_PRI = dr["CO_PRI"].Text();
                    i.ES_DOC_REC = dr["ES_DOC_REC"].Text();
                    i.CO_ETIQUETA_REC = dr["CO_ETIQUETA_REC"].Text();
                    i.IN_BUSCA_TEXTO = dr["IN_BUSCA_TEXTO"].Text();
                    i.TXESTADODOCUMENTODESTINO = dr["TXESTADODOCUMENTODESTINO"].Text();
                    i.TXEMPLEADODESTINO = dr["TXEMPLEADODESTINO"].Text();
                    r.Add(i);
                }
                return r;
            }
            finally
            {
                CerrarDr(cn, dr);
            }
        }

        public RemitoBussines() { data = new RemitoData(); }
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