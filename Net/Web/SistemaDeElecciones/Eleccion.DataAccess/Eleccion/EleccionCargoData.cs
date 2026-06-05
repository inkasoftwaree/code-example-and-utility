using Eleccion.Model.Eleccion;
using Eleccion.Utility.Base;
using Eleccion.Utility.Global;
using Oracle.ManagedDataAccess.Client;
using System.Data;
///<summary>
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
    public class EleccionCargoData : DataBase
    {
        public int? Insert(EleccionCargoModel c)
        {
            OracleParameter[] pr = new OracleParameter[4];
            pr[0] = new OracleParameter("i_IDELECCIONCARGO", OracleDbType.Int32);
            pr[0].Direction = ParameterDirection.InputOutput;
            pr[0].Value = c.IDELECCIONCARGO;
            pr[1] = new OracleParameter("i_IDCARGO", OracleDbType.Int32);
            pr[1].Value = c.IDCARGO;
            pr[2] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[2].Value = c.IDELECCION;

            pr[3] = new OracleParameter("i_IdUsuCre", OracleDbType.Int32, 4);
            pr[3].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Eleccioncargo.Insertt", pr);
            return pr[0].Num();
        }

        public void Update(EleccionCargoModel c)
        {
            OracleParameter[] pr = new OracleParameter[4];
            pr[0] = new OracleParameter("i_IDELECCIONCARGO", OracleDbType.Int32);
            pr[0].Value = c.IDELECCIONCARGO;
            pr[1] = new OracleParameter("i_IDCARGO", OracleDbType.Int32);
            pr[1].Value = c.IDCARGO;
            pr[2] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[2].Value = c.IDELECCION;

            pr[3] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[3].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Eleccioncargo.Updatee", pr);
        }

        public void UpdateState(EleccionCargoModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDELECCIONCARGO", OracleDbType.Int32);
            pr[0].Value = c.IDELECCIONCARGO;

            pr[01] = new OracleParameter("i_IdEstReg", OracleDbType.Int32);
            pr[01].Value = c.IdEstReg;
            pr[02] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[02].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Eleccioncargo.UpdateState", pr);
        }

        public void Delete(EleccionCargoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDELECCIONCARGO", OracleDbType.Int32);
            pr[0].Value = c.IDELECCIONCARGO;

            pr[01] = new OracleParameter("IdUsuEli", OracleDbType.Int32, 4);
            pr[01].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Eleccioncargo.Delete", pr);
        }

        public OracleDataReader GetAll(OracleConnection cn, EleccionCargoModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Eleccioncargo.GetAll", pr);
        }

        public OracleDataReader GetById(OracleConnection cn, EleccionCargoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDELECCIONCARGO", OracleDbType.Int32);
            pr[0].Value = c.IDELECCIONCARGO;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Eleccioncargo.GetById", pr);
        }

        public OracleDataReader GetAllActive(OracleConnection cn, EleccionCargoModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Eleccioncargo.GetAllActive", pr);
        }

    }
}