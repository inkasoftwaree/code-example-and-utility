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
    public class ListaData : DataBase
    {
        public int? Insert(ListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[4];
            pr[0] = new OracleParameter("i_NUORDEN", OracleDbType.Int32);
            pr[0].Value = c.NUORDEN;
            pr[1] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[1].Direction = ParameterDirection.InputOutput;
            pr[1].Value = c.IDLISTA;
            pr[2] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[2].Value = c.IDELECCION;

            pr[3] = new OracleParameter("i_IdUsuCre", OracleDbType.Int32, 4);
            pr[3].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Lista.Insertt", pr);
            return pr[1].Num();
        }

        public void Update(ListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[4];
            pr[0] = new OracleParameter("i_NUORDEN", OracleDbType.Int32);
            pr[0].Value = c.NUORDEN;
            pr[1] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[1].Value = c.IDLISTA;
            pr[2] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[2].Value = c.IDELECCION;

            pr[3] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[3].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Lista.Updatee", pr);
        }

        public void UpdateState(ListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDLISTA;

            pr[01] = new OracleParameter("i_IdEstReg", OracleDbType.Int32);
            pr[01].Value = c.IdEstReg;
            pr[02] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[02].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Lista.UpdateState", pr);
        }

        public void Delete(ListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDLISTA;

            pr[01] = new OracleParameter("IdUsuEli", OracleDbType.Int32, 4);
            pr[01].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Lista.Delete", pr);
        }

        public OracleDataReader GetAll(OracleConnection cn, ListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Lista.GetAll", pr);
        }

        public OracleDataReader GetById(OracleConnection cn, ListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDLISTA", OracleDbType.Int32);
            pr[0].Value = c.IDLISTA;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Lista.GetById", pr);
        }

        public OracleDataReader GetAllActive(OracleConnection cn, ListaModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Lista.GetAllActive", pr);
        }

    }
}