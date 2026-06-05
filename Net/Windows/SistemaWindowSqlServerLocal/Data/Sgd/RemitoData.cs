using Office.Model.Sgd;
using Office.Utility.DataAccess;
using Oracle.ManagedDataAccess.Client;

namespace Office.Data.Sgd
{
    public class RemitoData : OracleBaseData
    {
        public OracleDataReader GetAll(OracleConnection cn, RemitoModel c)
        {
            string sql = $@"Select   
    Remito.NUTUPAPLAZO,
   Remito.NUCORRELATIVOEXPEDIENTE,
   Remito.NUANIODOCUMENTO,
   Remito.NUEMISIONDOCUMENTO,
   Remito.TIPODOCUMENTO,
   Remito.FEEMISION,
   Remito.FECREACION,
   Remito.FEMODIFICACION,
   Remito.FEARCHIVO,
   Remito.IDEMISIONTIPO,
   Remito.TXEMISIONTIPO,
   Remito.TXEMISIONTIPODOCUMENTO,
   Remito.TXEMISIONNUMERODOCUMENTO,
   Remito.TXEMISIONDEPENDENCIA,
   Remito.TXEMISIONPROVEEDOR,
   Remito.TXEMISIONAPELLIDOPATERNO,
   Remito.TXEMISIONAPELLIDOMATERNO,
   Remito.TXEMISIONNOMBRE,
   Remito.IDTIPODOCUMENTO,
   Remito.NUDOCUMENTO,
   Remito.TI_DES,
   Remito.CO_EMP_DES,
   Remito.TXASUNTO,
   Remito.NUEXPEDIENTE,
   Remito.EXISTE_DOC,
   Remito.EXISTE_ANEXO,
   Remito.NU_DES,
   Remito.CO_PRI,
   Remito.ES_DOC_REC,
   Remito.CO_ETIQUETA_REC,
   Remito.IN_BUSCA_TEXTO,
   Remito.TXESTADODOCUMENTODESTINO,
   Remito.TXEMPLEADODESTINO
From IDOSGD.VW_REMITOSROP @SGDROP_LINK Remito
Where Remito.FEEMISION >= '{c.FEEMISION}'";

            return OracleHelper.ObtenerDR(cn, sql);
        }

    }


}