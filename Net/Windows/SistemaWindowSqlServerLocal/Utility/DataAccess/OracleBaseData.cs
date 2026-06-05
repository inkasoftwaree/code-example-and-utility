using Office.Utility.Enu;
using Oracle.ManagedDataAccess.Client;

namespace Office.Utility.DataAccess
{
    public class OracleBaseData : IDisposable
    {
        private OracleEntity _OracleHelper;
        private bool disposedValue = false;

        //Por Compatibilidad, despues eliminar
        public string Esquema
        {
            get
            {
                return Cripto.Cn(EnuCommon.BdOracle.OrgPolV2, EnuCommon.Key);
            }
        }
        protected virtual void Dispose(bool disposing)
        {
            if (!disposedValue)
            {
                if (disposing)
                {
                    _OracleHelper.Dispose();
                    _OracleHelper = null;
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

        public OracleEntity OracleHelper
        {
            get
            {
                return _OracleHelper;
            }
            set
            {
                _OracleHelper = value;
            }
        }

        // Public Sub Cambiar_Esquema(ByVal TX_ESQUEMA__ As String)
        // TX_ESQUEMA_ = TX_ESQUEMA__
        // OracleHelper_ = New Oracle_Entity(TX_ESQUEMA_, KEY)
        // End Sub

        public OracleBaseData()
        {
            _OracleHelper = new OracleEntity();// Oracle_Entity("CnOrgPolV2", "");
        }
        public void pCerrarDR(OracleConnection cn, OracleDataReader dr)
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