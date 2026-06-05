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
    public class VotacionListaData : DataBase
    {
        public int? Insert(VotacionListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[5];
            pr[0] = new OracleParameter("i_IDVOTACIONLISTA", OracleDbType.Int32);
            pr[0].Direction = ParameterDirection.InputOutput;
            pr[0].Value = c.IDVOTACIONLISTA;
            pr[1] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[1].Value = c.IDLISTA;
            pr[2] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[2].Value = c.IDELECCION;
            pr[3] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[3].Value = c.IDCANDIDATO;

            pr[4] = new OracleParameter("i_IdUsuCre", OracleDbType.Int32, 4);
            pr[4].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Votacionlista.Insertt", pr);
            return pr[0].Num();
        }

        public void Update(VotacionListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[5];
            pr[0] = new OracleParameter("i_IDVOTACIONLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDVOTACIONLISTA;
            pr[1] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[1].Value = c.IDLISTA;
            pr[2] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[2].Value = c.IDELECCION;
            pr[3] = new OracleParameter("i_IDCANDIDATO", OracleDbType.Int32);
            pr[3].Value = c.IDCANDIDATO;

            pr[4] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[4].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Votacionlista.Updatee", pr);
        }

        public void UpdateState(VotacionListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDVOTACIONLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDVOTACIONLISTA;

            pr[01] = new OracleParameter("i_IdEstReg", OracleDbType.Int32);
            pr[01].Value = c.IdEstReg;
            pr[02] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[02].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Votacionlista.UpdateState", pr);
        }

        public void Delete(VotacionListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDVOTACIONLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDVOTACIONLISTA;

            pr[01] = new OracleParameter("IdUsuEli", OracleDbType.Int32, 4);
            pr[01].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Votacionlista.Delete", pr);
        }

        public OracleDataReader GetAll(OracleConnection cn, VotacionListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Votacionlista.GetAll", pr);
        }

        public OracleDataReader GetById(OracleConnection cn, VotacionListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDVOTACIONLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDVOTACIONLISTA;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Votacionlista.GetById", pr);
        }

        public OracleDataReader GetAllActive(OracleConnection cn, VotacionListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Votacionlista.GetAllActive", pr);
        }

    }
}