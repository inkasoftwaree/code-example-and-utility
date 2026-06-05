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
    public class EleccionData : DataBase
    {
        public int? Insert(EleccionModel c)
        {
            OracleParameter[]? pr = new OracleParameter[5];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Direction = ParameterDirection.InputOutput;
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("i_TXELECCION", OracleDbType.Varchar2, 250);
            pr[1].Value = c.TXELECCION;

            pr[2] = new OracleParameter("i_FEELECCION", OracleDbType.Varchar2, 8);
            pr[2].Value = c.FEELECCION.FechaBd();

            pr[3] = new OracleParameter("FLDEFAULT", OracleDbType.Int32, 4);
            pr[3].Value = c.FLDEFAULT;

            pr[4] = new OracleParameter("i_IdUsuCre", OracleDbType.Int32, 4);
            pr[4].Value = c.IdUsuario;

           
            OracleHelper.EjecutarQR("Pkg_Eleccion.Insertt", pr);
            return pr[0].Num();
        }

        public void Update(EleccionModel c)
        {
            OracleParameter[] pr = new OracleParameter[5];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("i_TXELECCION", OracleDbType.Varchar2, 250);
            pr[1].Value = c.TXELECCION;

            pr[2] = new OracleParameter("i_FEELECCION", OracleDbType.Varchar2, 8);
            pr[2].Value = c.FEELECCION.FechaBd();

            pr[3] = new OracleParameter("FLDEFAULT", OracleDbType.Int32, 4);
            pr[3].Value = c.FLDEFAULT;

            pr[4] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[4].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Eleccion.Updatee", pr);
        }
        public void UpdateDefault(EleccionModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("FLDEFAULT", OracleDbType.Int32);
            pr[1].Value = c.FLDEFAULT;
            pr[2] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[2].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Eleccion.UpdateDefault", pr);
        }
        public void UpdateState(EleccionModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;

            pr[01] = new OracleParameter("i_IdEstReg", OracleDbType.Int32);
            pr[01].Value = c.IdEstReg;
            pr[02] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[02].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Eleccion.UpdateState", pr);
        }

        public void Delete(EleccionModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;

            pr[01] = new OracleParameter("IdUsuEli", OracleDbType.Int32, 4);
            pr[01].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Eleccion.Delete", pr);
        }

        public OracleDataReader GetAll(OracleConnection cn, EleccionModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Eleccion.GetAll", pr);
        }

        public OracleDataReader GetById(OracleConnection? cn, EleccionModel? c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Eleccion.GetById", pr);
        }

        public OracleDataReader GetByDefault(OracleConnection? cn)
        {
            OracleParameter[] pr = new OracleParameter[1];         
            pr[0] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Eleccion.GetByDefault", pr);
        }

        public OracleDataReader GetAllActive(OracleConnection cn, EleccionModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Eleccion.GetAllActive", pr);
        }

    }
}