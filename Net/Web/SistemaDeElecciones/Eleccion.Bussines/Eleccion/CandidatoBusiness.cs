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
    public class CandidatoBusiness : BusinessBase
    {
        CandidatoData data;
        public int? Insert(CandidatoModel c)
        {
            return data.Insert(c);
        }

        public void Update(CandidatoModel c)
        {
            data.Update(c);
        }

        public void UpdateState(CandidatoModel c)
        {
            data.UpdateState(c);
        }

        public void Delete(CandidatoModel c)
        {
            data.Delete(c);
        }

        public List<CandidatoModel> GetAll(CandidatoModel c)
        {
            List<CandidatoModel> r = new List<CandidatoModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    CandidatoModel i = new CandidatoModel();
                    i.IDCARGO = dr.Num("IDCARGO");
                    i.TXCARGO = dr.Text("TXCARGO");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.NUDOCUMENTO = dr.Text("NUDOCUMENTO");

                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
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

        public CandidatoModel GetById(CandidatoModel c)
        {
            CandidatoModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetById(cn, c);
                if (dr.Read())
                {
                    i = new CandidatoModel();
                    i.IDCARGO = dr.Num("IDCARGO");
                    i.TXCARGO = dr.Text("TXCARGO");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.NUDOCUMENTO = dr.Text("NUDOCUMENTO");

                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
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

        public List<CandidatoModel> GetAllActive(CandidatoModel c)
        {
            List<CandidatoModel> r = new List<CandidatoModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAllActive(cn, c);
                while (dr.Read())
                {
                    CandidatoModel i = new CandidatoModel();
                    i.IDCARGO = dr.Num("IDCARGO");
                    i.TXCARGO = dr.Text("TXCARGO");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.NUDOCUMENTO = dr.Text("NUDOCUMENTO");

                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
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

        public CandidatoBusiness()
        {
            data = new CandidatoData();
        }

        //Destruir Objetos
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data = new CandidatoData();
            }
            disposed = true;
            base.Dispose(disposing);
        }

        ~CandidatoBusiness() { Dispose(false); }
    }
}