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
    public class TachaBusiness : BusinessBase
    {
        TachaData data;
        public int? Insert(TachaModel c)
        {
            return data.Insert(c);
        }

        public void Update(TachaModel c)
        {
            data.Update(c);
        }

        public void UpdateState(TachaModel c)
        {
            data.UpdateState(c);
        }

        public void Delete(TachaModel c)
        {
            data.Delete(c);
        }

        public List<TachaModel> GetAll(TachaModel c)
        {
            List<TachaModel> r = new List<TachaModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAll(cn, c);
                while (dr.Read())
                {
                    TachaModel i = new TachaModel();
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.IDTACHA = dr.Num("IDTACHA");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
                    i.IDMOTIVO = dr.Num("IDMOTIVO");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDTIPOTACHA = dr.Num("IDTIPOTACHA");

                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");                    
                    i.TXAPELLIDOM = dr.Text("TXAPELLIDOM");
                    i.TXMOTIVOCANDIDATO = dr.Text("TXMOTIVOCANDIDATO");
                    i.TXMOTIVOLISTA = dr.Text("TXMOTIVOLISTA");
                    i.TXTIPOTACHA = dr.Text("TXTIPOTACHA");
                    i.NUORDEN = dr.Num("NUORDEN");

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

        public TachaModel GetById(TachaModel c)
        {
            TachaModel? i = null;
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetById(cn, c);
                if (dr.Read())
                {
                    i = new TachaModel();
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.IDTACHA = dr.Num("IDTACHA");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
                    i.IDMOTIVO = dr.Num("IDMOTIVO");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDTIPOTACHA = dr.Num("IDTIPOTACHA");

                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
                    i.TXAPELLIDOM = dr.Text("TXAPELLIDOM");
                    i.TXMOTIVOCANDIDATO = dr.Text("TXMOTIVOCANDIDATO");
                    i.TXMOTIVOLISTA = dr.Text("TXMOTIVOLISTA");
                    i.TXTIPOTACHA = dr.Text("TXTIPOTACHA");
                    i.NUORDEN = dr.Num("NUORDEN");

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

        public List<TachaModel> GetAllActive(TachaModel c)
        {
            List<TachaModel> r = new List<TachaModel>();
            OracleConnection cn = new OracleConnection(EsquemaDefault);
            OracleDataReader? dr = null;
            try
            {
                dr = data.GetAllActive(cn, c);
                while (dr.Read())
                {
                    TachaModel i = new TachaModel();
                    i.IDELECCION = dr.Num("IDELECCION");
                    i.IDTACHA = dr.Num("IDTACHA");
                    i.IDCANDIDATO = dr.Num("IDCANDIDATO");
                    i.IDMOTIVO = dr.Num("IDMOTIVO");
                    i.IDLISTA = dr.Num("IDLISTA");
                    i.IDTIPOTACHA = dr.Num("IDTIPOTACHA");

                    i.TXNOMBRE = dr.Text("TXNOMBRE");
                    i.TXAPELLIDOP = dr.Text("TXAPELLIDOP");
                    i.TXAPELLIDOM = dr.Text("TXAPELLIDOM");
                    i.TXMOTIVOCANDIDATO = dr.Text("TXMOTIVOCANDIDATO");
                    i.TXMOTIVOLISTA = dr.Text("TXMOTIVOLISTA");
                    i.TXTIPOTACHA = dr.Text("TXTIPOTACHA");
                    i.NUORDEN = dr.Num("NUORDEN");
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

        public TachaBusiness()
        {
            data = new TachaData();
        }

        //Destruir Objetos
        bool disposed = false;
        protected override void Dispose(bool disposing)
        {
            if (disposed) return;
            if (disposing)
            {
                data = new TachaData();
            }
            disposed = true;
            base.Dispose(disposing);
        }

        ~TachaBusiness() { Dispose(false); }
    }
}