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
    public class PadronData : DataBase
    {
        public int? Insert(PadronModel c)
        {
            OracleParameter[] pr = new OracleParameter[7];
            pr[0] = new OracleParameter("i_NUDOCUMENTO", OracleDbType.Varchar2, 8);
            pr[0].Value = c.NUDOCUMENTO;
            pr[1] = new OracleParameter("i_IDPADRON", OracleDbType.Int32);
            pr[1].Direction = ParameterDirection.InputOutput;
            pr[1].Value = c.IDPADRON;
            pr[2] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[2].Value = c.IDELECCION;
            pr[3] = new OracleParameter("i_TXAPELLIDOP", OracleDbType.Varchar2, 40);
            pr[3].Value = c.TXAPELLIDOP;
            pr[4] = new OracleParameter("i_TXNOMBRE", OracleDbType.Varchar2, 60);
            pr[4].Value = c.TXNOMBRE;
            pr[5] = new OracleParameter("i_TXAPELLIDOM", OracleDbType.Varchar2, 81);
            pr[5].Value = c.TXAPELLIDOM;

            pr[6] = new OracleParameter("i_IdUsuCre", OracleDbType.Int32, 4);
            pr[6].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Padron.Insertt", pr);
            return pr[1].Num();
        }

        public void Update(PadronModel c)
        {
            OracleParameter[] pr = new OracleParameter[7];
            pr[0] = new OracleParameter("i_NUDOCUMENTO", OracleDbType.Varchar2, 8);
            pr[0].Value = c.NUDOCUMENTO;
            pr[1] = new OracleParameter("i_IDPADRON", OracleDbType.Int32);
            pr[1].Value = c.IDPADRON;
            pr[2] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[2].Value = c.IDELECCION;
            pr[3] = new OracleParameter("i_TXAPELLIDOP", OracleDbType.Varchar2, 40);
            pr[3].Value = c.TXAPELLIDOP;
            pr[4] = new OracleParameter("i_TXNOMBRE", OracleDbType.Varchar2, 60);
            pr[4].Value = c.TXNOMBRE;
            pr[5] = new OracleParameter("i_TXAPELLIDOM", OracleDbType.Varchar2, 81);
            pr[5].Value = c.TXAPELLIDOM;

            pr[6] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[6].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Padron.Updatee", pr);
        }

        public void UpdateState(PadronModel c)
        {
            OracleParameter[] pr = new OracleParameter[3];
            pr[0] = new OracleParameter("i_IDPADRON", OracleDbType.Int32);
            pr[0].Value = c.IDPADRON;

            pr[01] = new OracleParameter("i_IdEstReg", OracleDbType.Int32);
            pr[01].Value = c.IdEstReg;
            pr[02] = new OracleParameter("i_IdUsuMod", OracleDbType.Int32, 4);
            pr[02].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Padron.UpdateState", pr);
        }

        public void Delete(PadronModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDPADRON", OracleDbType.Int32);
            pr[0].Value = c.IDPADRON;

            pr[01] = new OracleParameter("IdUsuEli", OracleDbType.Int32, 4);
            pr[01].Value = c.IdUsuario;
            OracleHelper.EjecutarQR("Pkg_Padron.Delete", pr);
        }

        public OracleDataReader GetAll(OracleConnection cn, PadronModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Padron.GetAll", pr);
        }

        public OracleDataReader GetById(OracleConnection cn, PadronModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDPADRON", OracleDbType.Int32);
            pr[0].Value = c.IDPADRON;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Padron.GetById", pr);
        }

        public OracleDataReader GetByDocumento(OracleConnection cn, PadronModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_NUDOCUMENTO", OracleDbType.Char); pr[0].Size = 8;
            pr[0].Value = c.NUDOCUMENTO;
            pr[1] = new OracleParameter("i_Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Padron.GetByDocumento", pr);
        }

        public OracleDataReader GetAllActive(OracleConnection cn, PadronModel c)
        {
            OracleParameter[] pr = new OracleParameter[2];
            pr[0] = new OracleParameter("i_IDELECCION", OracleDbType.Int32);
            pr[0].Value = c.IDELECCION;
            pr[1] = new OracleParameter("Rc", OracleDbType.RefCursor, ParameterDirection.Output);
            return OracleHelper.ObtenerDR(cn, "Pkg_Padron.GetAllActive", pr);
        }

    }
}