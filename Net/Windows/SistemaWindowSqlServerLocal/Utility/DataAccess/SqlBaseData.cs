using Microsoft.Data.SqlClient;
using Office.Utility.Enu;

namespace Office.Utility.DataAccess
{
    public class SqlBaseData : IDisposable
    {
        private SqlEntity _SqlHelper;
        private bool disposedValue = false;

        //Por Compatibilidad, despues eliminar
        public string Esquema
        {
            get
            {
                return Cripto.Cn(EnuCommon.BdSqlServer.Local, EnuCommon.Key);
            }
        }
        protected virtual void Dispose(bool disposing)
        {
            if (!disposedValue)
            {
                if (disposing)
                {
                    _SqlHelper.Dispose();
                    _SqlHelper = null;
                }
            }
            disposedValue = true;
        }

        // Visual Basic agregó este código para implementar correctamente el modelo descartable.
        public void Dispose()
        {
            // No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        //public Oracle_Entity ORACLEHELPER
        //{
        //    get { return _OracleHelper; }
        //    set { _OracleHelper = value; }
        //}

        public SqlEntity SqlHelper
        {
            get
            {
                return _SqlHelper;
            }
            set
            {
                _SqlHelper = value;
            }
        }

        // Public Sub Cambiar_Esquema(ByVal TX_ESQUEMA__ As String)
        // TX_ESQUEMA_ = TX_ESQUEMA__
        // OracleHelper_ = New Oracle_Entity(TX_ESQUEMA_, KEY)
        // End Sub

        public SqlBaseData()
        {
            _SqlHelper = new SqlEntity();// Oracle_Entity("CnOrgPolV2", "");
        }
        public void pCerrarDR(SqlConnection cn, SqlDataReader dr)
        {
            if (!(dr == null))
            {
                if (dr.IsClosed == false)
                    dr.Close();
                dr.Dispose();
                dr = null;
            }
            cn.Close();
            cn.Dispose();
            cn = null;
        }
    }
}