using Eleccion.Model.Eleccion;
using Eleccion.Utility.Base;
using Eleccion.Utility.Global;
using Oracle.ManagedDataAccess.Client;
using System.Data;
///<summary>
///
///</summary>
///<remarks>
///</remarks>
///<history>
/// t[Jonatan Abregu]	24/10/2022	Created
///</history>
namespace Eleccion.Data.Eleccion
{
    public class TachaData : DataBase
    {
        public int? Insert(TachaModel c)
        {
            OracleParameter[] pr = new OracleParameter[7];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("i_IDTACHA", OracleDbType.Int32);
            pr[1].Direction = ParameterDirection.InputOutput;
            pr[1].Value = c.IDTACHA;
            pr[2] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[2].Value = c.IDCANDIDATO;
            pr[3] = new OracleParameter("i_IDMOTIVO", OracleDbType.Int32);
            pr[3].Value = c.IDMOTIVO;
            pr[4] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[4].Value = c.IDLISTA;
            pr[5] = new OracleParameter("i_IDTIPOTACHA", OracleDbType.Int32);
            pr[5].Value = c.IDTIPOTACHA;

            pr[6] = new OracleParameter("i_IdUsuCre", OracleDbType.Int32, 4);
            pr[6].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tacha.Insertt", pr);
            return pr[1].Num();
        }

        public void Update(TachaModel c)
        {
            OracleParameter[] pr = new OracleParameter[7];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("i_IDTACHA", OracleDbType.Int32);
            pr[1].Value = c.IDTACHA;
            pr[2] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[2].Value = c.IDCANDIDATO;
            pr[3] = new OracleParameter("i_IDMOTIVO", OracleDbType.Int32);
            pr[3].Value = c.IDMOTIVO;
            pr[4] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[4].Value = c.IDLISTA;
            pr[5] = new OracleParameter("i_IDTIPOTACHA", OracleDbType.Int32);
            pr[5].Value = c.IDTIPOTACHA;

            pr[6] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[6].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tacha.Updatee", pr);
        }

        public void UpdateState(TachaModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDTACHA", OracleDbType.Int32);
            pr[0].Value = c.IDTACHA;

            pr[01] = new OracleParameter("i_IdEstReg", OracleDbType.Int32);
            pr[01].Value = c.IdEstReg;
            pr[02] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[02].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tacha.UpdateState", pr);
        }

        public void Delete(TachaModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDTACHA", OracleDbType.Int32);
            pr[0].Value = c.IDTACHA;

            pr[01] = new OracleParameter("IdUsuEli", OracleDbType.Int32, 4);
            pr[01].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tacha.Delete", pr);
        }

        public OracleDataReader GetAll(OracleConnection cn, TachaModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Tacha.GetAll", pr);
        }

        public OracleDataReader GetById(OracleConnection cn, TachaModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDTACHA", OracleDbType.Int32);
            pr[0].Value = c.IDTACHA;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Tacha.GetById", pr);
        }

        public OracleDataReader GetAllActive(OracleConnection cn, TachaModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Tacha.GetAllActive", pr);
        }

    }
}