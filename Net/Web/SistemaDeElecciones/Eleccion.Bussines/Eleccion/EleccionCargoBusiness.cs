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
    public class EleccionCargoBusiness : BusinessBase
    {
        EleccionCargoData data;
        public int? Insert(EleccionCargoModel c)
        {
            return data.Insert(c);
        }

        public void Update(EleccionCargoModel c)
        {
            data.Update(c);
        }

        public void UpdateState(EleccionCargoModel c)
        {
            data.UpdateState(c);
        }

        public void Delete(EleccionCargoModel c)
        {
            data.Delete(c);
        }

        public List<EleccionCargoModel> GetAll(EleccionCargoModel c)
        {
            List<EleccionCargoModel> r = new List<EleccionCargoModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    EleccionCargoModel i = new EleccionCargoModel();
                    i.IDELECCIONCARGO = dr.Num("IDELECCIONCARGO");
                    i.IDCARGO = dr.Num("IDCARGO");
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

        public EleccionCargoModel GetById(EleccionCargoModel c)
        {
            EleccionCargoModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetById(cn, c);
                if (dr.Read())
                {
                    i = new EleccionCargoModel();
                    i.IDELECCIONCARGO = dr.Num("IDELECCIONCARGO");
                    i.IDCARGO = dr.Num("IDCARGO");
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

        public List<EleccionCargoModel> GetAllActive(EleccionCargoModel c)
        {
            List<EleccionCargoModel> r = new List<EleccionCargoModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAllActive(cn, c);
                while (dr.Read())
                {
                    EleccionCargoModel i = new EleccionCargoModel();
                    i.IDELECCIONCARGO = dr.Num("IDELECCIONCARGO");
                    i.IDCARGO = dr.Num("IDCARGO");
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

        public EleccionCargoBusiness()
        {
            data = new EleccionCargoData();
        }

        //Destruir Objetos
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data = new EleccionCargoData();
            }
            disposed = true;
            base.Dispose(disposing);
        }

        ~EleccionCargoBusiness() { Dispose(false); }
    }
}