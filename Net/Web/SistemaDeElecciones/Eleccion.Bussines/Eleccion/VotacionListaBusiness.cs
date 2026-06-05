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
    public class VotacionListaBusiness : BusinessBase
    {
        VotacionListaData data;
        public int? Insert(VotacionListaModel c)
        {
            return data.Insert(c);
        }

        public void Update(VotacionListaModel c)
        {
            data.Update(c);
        }

        public void UpdateState(VotacionListaModel c)
        {
            data.UpdateState(c);
        }

        public void Delete(VotacionListaModel c)
        {
            data.Delete(c);
        }

        public List<VotacionListaModel> GetAll(VotacionListaModel c)
        {
            List<VotacionListaModel> r = new List<VotacionListaModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    VotacionListaModel i = new VotacionListaModel();
                    i.IDVOTACIONLISTA = dr.Num("IDVOTACIONLISTA");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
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

        public VotacionListaModel GetById(VotacionListaModel c)
        {
            VotacionListaModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetById(cn, c);
                if (dr.Read())
                {
                    i = new VotacionListaModel();
                    i.IDVOTACIONLISTA = dr.Num("IDVOTACIONLISTA");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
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

        public List<VotacionListaModel> GetAllActive(VotacionListaModel c)
        {
            List<VotacionListaModel> r = new List<VotacionListaModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAllActive(cn, c);
                while (dr.Read())
                {
                    VotacionListaModel i = new VotacionListaModel();
                    i.IDVOTACIONLISTA = dr.Num("IDVOTACIONLISTA");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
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

        public VotacionListaBusiness()
        {
            data = new VotacionListaData();
        }

        //Destruir Objetos
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data = new VotacionListaData();
            }
            disposed = true;
            base.Dispose(disposing);
        }

        ~VotacionListaBusiness() { Dispose(false); }
    }
}