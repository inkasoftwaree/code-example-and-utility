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
    public class CandidatoData : DataBase
    {
        public int? Insert(CandidatoModel c)
        {
            OracleParameter[] pr = new OracleParameter[7];
            pr[0] = new OracleParameter("i_IDCARGO", OracleDbType.Int32);
            pr[0].Value = c.IDCARGO;
            pr[1] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[1].Value = c.IDELECCION;
            pr[2] = new OracleParameter("i_NUORDEN", OracleDbType.Int32);
            pr[2].Value = c.NUORDEN;
            pr[3] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[3].Direction = ParameterDirection.InputOutput;
            pr[3].Value = c.IDCANDIDATO;
            pr[4] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[4].Value = c.IDLISTA;
            pr[5] = new OracleParameter("i_NUDOCUMENTO", OracleDbType.Int32);
            pr[5].Value = c.NUDOCUMENTO;

            pr[6] = new OracleParameter("i_IdUsuCre", OracleDbType.Int32, 4);
            pr[6].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Candidato.Insertt", pr);
            return pr[3].Num();
        }

        public void Update(CandidatoModel c)
        {
            OracleParameter[] pr = new OracleParameter[7];
            pr[0] = new OracleParameter("i_IDCARGO", OracleDbType.Int32);
            pr[0].Value = c.IDCARGO;
            pr[1] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[1].Value = c.IDELECCION;
            pr[2] = new OracleParameter("i_NUORDEN", OracleDbType.Int32);
            pr[2].Value = c.NUORDEN;
            pr[3] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[3].Value = c.IDCANDIDATO;
            pr[4] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[4].Value = c.IDLISTA;
            pr[5] = new OracleParameter("i_NUDOCUMENTO", OracleDbType.Int32);
            pr[5].Value = c.NUDOCUMENTO;

            pr[6] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[6].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Candidato.Updatee", pr);
        }

        public void UpdateState(CandidatoModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[0].Value = c.IDCANDIDATO;

            pr[01] = new OracleParameter("i_IdEstReg", OracleDbType.Int32);
            pr[01].Value = c.IdEstReg;
            pr[02] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[02].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Candidato.UpdateState", pr);
        }

        public void Delete(CandidatoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[0].Value = c.IDCANDIDATO;

            pr[01] = new OracleParameter("IdUsuEli", OracleDbType.Int32, 4);
            pr[01].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Candidato.Delete", pr);
        }

        public OracleDataReader GetAll(OracleConnection cn, CandidatoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDLISTA;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Candidato.GetAll", pr);
        }

        public OracleDataReader GetById(OracleConnection cn, CandidatoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[0].Value = c.IDCANDIDATO;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Candidato.GetById", pr);
        }

        public OracleDataReader GetAllActive(OracleConnection cn, CandidatoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDLISTA;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Candidato.GetAllActive", pr);
        }

    }
}