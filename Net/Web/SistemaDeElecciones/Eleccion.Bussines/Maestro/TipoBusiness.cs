using Eleccion.Data.Maestro;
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
namespace Eleccion.Business.Maestro
{
    public class TipoBusiness : BusinessBase
    {
        TipoData data;
        public int? Insert(TipoModel c)
        {
            return data.Insert(c);
        }

        public void Update(TipoModel c)
        {
            data.Update(c);
        }

        public void UpdateState(TipoModel c)
        {
            data.UpdateState(c);
        }

        public void Delete(TipoModel c)
        {
            data.Delete(c);
        }

        public void UpdateDefault(TipoModel c)
        {
            data.UpdateDefault(c);
        }

        public List<TipoModel> GetAll(TipoModel c)
        {
            List<TipoModel> r = new List<TipoModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    TipoModel i = new TipoModel();
                    i.IDGRUPO = dr.Num("IDGRUPO");
                    i.TXDESCRIPCION = dr.Text("TXDESCRIPCION");
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.TXTIPO = dr.Text("TXTIPO");
                    i.IDTIPO = dr.Num("IDTIPO");
                    i.TXVALOR = dr.Text("TXVALOR");
                    i.TXSIGLA = dr.Text("TXSIGLA");
                    i.FlDefault = dr.Num("FLDEFAULT");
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

        public TipoModel GetById(TipoModel c)
        {
            TipoModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetById(cn, c);
                if (dr.Read())
                {
                    i = new TipoModel();
                    i.IDGRUPO = dr.Num("IDGRUPO");
                    i.TXDESCRIPCION = dr.Text("TXDESCRIPCION");
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.TXTIPO = dr.Text("TXTIPO");
                    i.IDTIPO = dr.Num("IDTIPO");
                    i.TXVALOR = dr.Text("TXVALOR");
                    i.TXSIGLA = dr.Text("TXSIGLA");
                    i.FlDefault = dr.Num("FLDEFAULT");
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

        public TipoModel GetGrupoById(TipoModel c)
        {
            TipoModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetGrupoById(cn, c);
                if (dr.Read())
                {
                    i = new TipoModel();
                    i.IDGRUPO = dr.Num("IDGRUPO");
                    i.TXDESCRIPCION = dr.Text("TXDESCRIPCION");
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.TXTIPO = dr.Text("TXTIPO");
                    i.IDTIPO = dr.Num("IDTIPO");
                    i.TXVALOR = dr.Text("TXVALOR");
                    i.TXSIGLA = dr.Text("TXSIGLA");
                    i.FlDefault = dr.Num("FLDEFAULT");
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

        public List<TipoModel> GetAllActive(TipoModel c)
        {
            List<TipoModel> r = new List<TipoModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAllActive(cn, c);
                while (dr.Read())
                {
                    TipoModel i = new TipoModel();
                    i.IDGRUPO = dr.Num("IDGRUPO");
                    i.TXDESCRIPCION = dr.Text("TXDESCRIPCION");
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.TXTIPO = dr.Text("TXTIPO");
                    i.IDTIPO = dr.Num("IDTIPO");
                    i.TXVALOR = dr.Text("TXVALOR");
                    i.FlDefault = dr.Num("FLDEFAULT");
                    i.TXSIGLA = dr.Text("TXSIGLA");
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

        public List<TipoModel> GetGrupoAllActive(TipoModel c)
        {
            List<TipoModel> r = new List<TipoModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetGrupoAllActive(cn, c);
                while (dr.Read())
                {
                    TipoModel i = new TipoModel();
                    i.IDGRUPO = dr.Num("IDGRUPO");
                    i.TXDESCRIPCION = dr.Text("TXDESCRIPCION");
                    i.NUORDEN = dr.Num("NUORDEN");
                    i.TXTIPO = dr.Text("TXTIPO");
                    i.IDTIPO = dr.Num("IDTIPO");
                    i.TXVALOR = dr.Text("TXVALOR");
                    i.FlDefault = dr.Num("FLDEFAULT");
                    i.TXSIGLA = dr.Text("TXSIGLA");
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

        public TipoBusiness()
        {
            data = new TipoData();
        }

        //Destruir Objetos
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data = new TipoData();
            }
            disposed = true;
            base.Dispose(disposing);
        }

        ~TipoBusiness() { Dispose(false); }
    }
}