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
    public class EleccionBusiness : BusinessBase
    {
        EleccionData data;
        public int? Insert(EleccionModel c)
        {
            return data.Insert(c);
        }

        public void Update(EleccionModel c)
        {
            data.Update(c);
        }

        public void UpdateState(EleccionModel c)
        {
            data.UpdateState(c);
        }

        public void Delete(EleccionModel c)
        {
            data.Delete(c);
        }
        public void UpdateDefault(EleccionModel c)
        {
            data.UpdateDefault(c);
        }

        public List<EleccionModel> GetAll(EleccionModel c)
        {
            List<EleccionModel> r = new List<EleccionModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    EleccionModel i = new EleccionModel();
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.TXELECCION = dr.Text("TXELECCION");
                    i.FEELECCION = dr.Text("FEELECCION");
                    i.FLDEFAULT = dr.Num("FLDEFAULT");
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

        public EleccionModel? GetById(EleccionModel? c)
        {
            EleccionModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetById(cn, c);
                if (dr.Read())
                {
                    i = new EleccionModel();
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.TXELECCION = dr.Text("TXELECCION");
                    i.FEELECCION = dr.Text("FEELECCION");
                    i.FLDEFAULT = dr.Num("FLDEFAULT");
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
        public EleccionModel? GetByDefault()
        {
            EleccionModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetByDefault(cn);
                if (dr.Read())
                {
                    i = new EleccionModel();
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.TXELECCION = dr.Text("TXELECCION");
                    i.FEELECCION = dr.Text("FEELECCION");
                    i.FLDEFAULT = dr.Num("FLDEFAULT");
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
        public List<EleccionModel> GetAllActive(EleccionModel c)
        {
            List<EleccionModel> r = new List<EleccionModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAllActive(cn, c);
                while (dr.Read())
                {
                    EleccionModel i = new EleccionModel();
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.TXELECCION = dr.Text("TXELECCION");
                    i.FEELECCION = dr.Text("FEELECCION");
                    i.FLDEFAULT = dr.Num("FLDEFAULT");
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

        public EleccionBusiness()
        {
            data = new EleccionData();
        }

        //Destruir Objetos
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data = new EleccionData();
            }
            disposed = true;
            base.Dispose(disposing);
        }

        ~EleccionBusiness() { Dispose(false); }
    }
}