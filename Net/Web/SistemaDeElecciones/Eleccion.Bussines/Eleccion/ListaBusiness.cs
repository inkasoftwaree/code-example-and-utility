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
    public class ListaBusiness : BusinessBase
    {
        ListaData data;
        public int? Insert(ListaModel c)
        {
            return data.Insert(c);
        }

        public void Update(ListaModel c)
        {
            data.Update(c);
        }

        public void UpdateState(ListaModel c)
        {
            data.UpdateState(c);
        }

        public void Delete(ListaModel c)
        {
            data.Delete(c);
        }

        public List<ListaModel> GetAll(ListaModel c)
        {
            List<ListaModel> r = new List<ListaModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    ListaModel i = new ListaModel();
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDELECCION = dr.Num("IDELECCION");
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

        public ListaModel GetById(ListaModel c)
        {
            ListaModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetById(cn, c);
                if (dr.Read())
                {
                    i = new ListaModel();
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDELECCION = dr.Num("IDELECCION");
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

        public List<ListaModel> GetAllActive(ListaModel c)
        {
            List<ListaModel> r = new List<ListaModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAllActive(cn, c);
                while (dr.Read())
                {
                    ListaModel i = new ListaModel();
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDELECCION = dr.Num("IDELECCION");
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

        public ListaBusiness()
        {
            data = new ListaData();
        }

        //Destruir Objetos
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data = new ListaData();
            }
            disposed = true;
            base.Dispose(disposing);
        }

        ~ListaBusiness() { Dispose(false); }
    }
}