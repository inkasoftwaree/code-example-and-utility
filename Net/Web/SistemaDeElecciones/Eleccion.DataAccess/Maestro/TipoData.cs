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
namespace Eleccion.Data.Maestro
{
    public class TipoData : DataBase
    {
        public int? Insert(TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[9];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);         
            pr[0].Value = c.IDGRUPO;
            pr[1] = new OracleParameter("i_TXDESCRIPCION", OracleDbType.Varchar2, 150);
            pr[1].Value = c.TXDESCRIPCION;
            pr[2] = new OracleParameter("i_NUORDEN", OracleDbType.Int32);
            pr[2].Value = c.NUORDEN;
            pr[3] = new OracleParameter("i_TXTIPO", OracleDbType.Varchar2, 300);            
            pr[3].Value = c.TXTIPO;
            pr[4] = new OracleParameter("i_IDTIPO", OracleDbType.Int32);
            pr[4].Direction = ParameterDirection.InputOutput;
            pr[4].Value = c.IDTIPO;
            pr[5] = new OracleParameter("i_TXVALOR", OracleDbType.Varchar2, 150);
            pr[5].Value = c.TXVALOR;
            pr[6] = new OracleParameter("i_TXSIGLA", OracleDbType.Varchar2, 5);
            pr[6].Value = c.TXSIGLA;

            pr[7] = new OracleParameter("i_FLDEFAULT", OracleDbType.Int32);            
            pr[7].Value = c.FlDefault;

            pr[8] = new OracleParameter("i_IdUsuCre", OracleDbType.Int32, 4);
            pr[8].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tipo.Insertt", pr);
            return pr[4].Num();
        }

        public void Update(TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[9];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);
            pr[0].Value = c.IDGRUPO;
            pr[1] = new OracleParameter("i_TXDESCRIPCION", OracleDbType.Varchar2, 150);
            pr[1].Value = c.TXDESCRIPCION;
            pr[2] = new OracleParameter("i_NUORDEN", OracleDbType.Int32);
            pr[2].Value = c.NUORDEN;
            pr[3] = new OracleParameter("i_TXTIPO", OracleDbType.Varchar2, 300);
            pr[3].Value = c.TXTIPO;
            pr[4] = new OracleParameter("i_IDTIPO", OracleDbType.Int32);
            pr[4].Value = c.IDTIPO;
            pr[5] = new OracleParameter("i_TXVALOR", OracleDbType.Varchar2, 150);
            pr[5].Value = c.TXVALOR;
            pr[6] = new OracleParameter("i_TXSIGLA", OracleDbType.Varchar2, 5);
            pr[6].Value = c.TXSIGLA;

            pr[7] = new OracleParameter("i_FLDEFAULT", OracleDbType.Int32);
            pr[7].Value = c.FlDefault;

            pr[8] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[8].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tipo.Updatee", pr);
        }

        public void UpdateState(TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[5];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);
            pr[0].Value = c.IDGRUPO;
            pr[1] = new OracleParameter("i_TXTIPO", OracleDbType.Varchar2, 300);
            pr[1].Value = c.TXTIPO;
            pr[2] = new OracleParameter("i_IDTIPO", OracleDbType.Int32);
            pr[2].Value = c.IDTIPO;

            pr[3] = new OracleParameter("i_IdEstReg", OracleDbType.Int32);
            pr[3].Value = c.IdEstReg;
            pr[4] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[4].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tipo.UpdateState", pr);
        }

        public void UpdateDefault(TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[4];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);
            pr[0].Value = c.IDGRUPO;          
            pr[1] = new OracleParameter("i_IDTIPO", OracleDbType.Int32);
            pr[1].Value = c.IDTIPO;

            pr[2] = new OracleParameter("FlDefault", OracleDbType.Int32);
            pr[2].Value = c.FlDefault;
            pr[3] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[3].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tipo.UpdateDefault", pr);
        }

        public void Delete(TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[4];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);
            pr[0].Value = c.IDGRUPO;
            pr[1] = new OracleParameter("i_TXTIPO", OracleDbType.Varchar2, 300);
            pr[1].Value = c.TXTIPO;
            pr[2] = new OracleParameter("i_IDTIPO", OracleDbType.Int32);
            pr[2].Value = c.IDTIPO;

            pr[3] = new OracleParameter("IdUsuEli", OracleDbType.Int32, 4);
            pr[3].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Tipo.Delete", pr);
        }

        public OracleDataReader GetAll(OracleConnection cn, TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);
            pr[0].Value = c.IDGRUPO;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Tipo.GetAll", pr);
        }

        public OracleDataReader GetById(OracleConnection cn, TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);
            pr[0].Value = c.IDGRUPO;
            pr[1] = new OracleParameter("i_IDTIPO", OracleDbType.Int32);
            pr[1].Value = c.IDTIPO;
            pr[2] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Tipo.GetById", pr);
        }

        public OracleDataReader GetAllActive(OracleConnection cn, TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);
            pr[0].Value = c.IDGRUPO;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Tipo.GetAllActive", pr);
        }

        public OracleDataReader GetGrupoAllActive(OracleConnection cn, TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[1];
            pr[0] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Tipo.GetGrupoAllActive", pr);
        }

        public OracleDataReader GetGrupoById(OracleConnection cn, TipoModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDGRUPO", OracleDbType.Int32);
            pr[0].Value = c.IDGRUPO;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Tipo.GetGrupoById", pr);
        }

    }
}