using Eleccion.Data.Eleccion;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Base;
using Eleccion.Utility.Global;
using Oracle.ManagedDataAccess.Client;
///<summary>
///
///</summary>
///<remarks>
///</remarks>
///<history>
/// t[Jonatan Abregu]	24/10/2022	Created
///</history>
namespace Eleccion.Business.Eleccion
{
    public class PadronBusiness : BusinessBase
    {
        PadronData data;
        public int? Insert(PadronModel c)
        {
            return data.Insert(c);
        }

        public void Update(PadronModel c)
        {
            data.Update(c);
        }

        public void UpdateState(PadronModel c)
        {
            data.UpdateState(c);
        }

        public void Delete(PadronModel c)
        {
            data.Delete(c);
        }

        public List<PadronModel> GetAll(PadronModel c)
        {
            List<PadronModel> r = new List<PadronModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    PadronModel i = new PadronModel();
                    i.NUDOCUMENTO = dr.Text("NUDOCUMENTO");
                    i.IDPADRON = dr.Num("IDPADRON");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOM = dr.Text("TXAPELLIDOM");
                    i.IdEstReg = dr.Num("IdEstReg");
                    r.Add(i);
                }
                return r;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                pCerrarDr(cn, dr);
            }
        }

        public PadronModel GetById(PadronModel c)
        {
            PadronModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetById(cn, c);
                if (dr.Read())
                {
                    i = new PadronModel();
                    i.NUDOCUMENTO = dr.Text("NUDOCUMENTO");
                    i.IDPADRON = dr.Num("IDPADRON");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOM = dr.Text("TXAPELLIDOM");
                    i.IdEstReg = dr.Num("IdEstReg");
                }
                return i;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                pCerrarDr(cn, dr);
            }
        }


        public PadronModel GetByDocumento(PadronModel c)
        {
            PadronModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetByDocumento(cn, c);
                if (dr.Read())
                {
                    i = new PadronModel();
                    i.NUDOCUMENTO = dr.Text("NUDOCUMENTO");
                    i.IDPADRON = dr.Num("IDPADRON");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOM = dr.Text("TXAPELLIDOM");
                    i.IdEstReg = dr.Num("IdEstReg");
                }
                return i;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                pCerrarDr(cn, dr);
            }
        }

        public List<PadronModel> GetAllActive(PadronModel c)
        {
            List<PadronModel> r = new List<PadronModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAllActive(cn, c);
                while (dr.Read())
                {
                    PadronModel i = new PadronModel();
                    i.NUDOCUMENTO = dr.Text("NUDOCUMENTO");
                    i.IDPADRON = dr.Num("IDPADRON");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOM = dr.Text("TXAPELLIDOM");
                    r.Add(i);
                }
                return r;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                pCerrarDr(cn, dr);
            }
        }

        public PadronBusiness()
        {
            data = new PadronData();
        }

        //Destruir Objetos
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data = new PadronData();
            }
            disposed = true;
            base.Dispose(disposing);
        }

        ~PadronBusiness() { Dispose(false); }
    }
}