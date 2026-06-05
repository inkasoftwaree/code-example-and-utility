using Office.Utility.DataAccess;
using Office.Utility.Enu;
using Oracle.ManagedDataAccess.Client;

namespace Office.Utility.Bussines
{
    public class OracleBaseBussines : IDisposable
    {
        private OracleBaseData data;

        public OracleBaseBussines()
        {
            data = new OracleBaseData();
        }

        public string EquemaOrgPolV2
        {
            get { return Cripto.Cn(EnuCommon.BdOracle.OrgPolV2, EnuCommon.Key); }
        }

        public string EquemaOrgPolV2Read
        {
            get { return Cripto.Cn(EnuCommon.BdOracle.OrgPolV2Read, EnuCommon.Key); }
        }

        public string EquemaMtd
        {
            get { return Cripto.Cn(EnuCommon.BdOracle.Mtd, EnuCommon.Key); }
        }

        public string EquemaMtdRead
        {
            get { return Cripto.Cn(EnuCommon.BdOracle.MtdRead, EnuCommon.Key); }
        }

        public void CerrarDr(OracleConnection CN, OracleDataReader DR)
        {
            if (!(DR == null))
            {
                if (DR.IsClosed == false)
                    DR.Close();
                DR.Dispose();
                DR = null;
            }
            CN.Close();
            CN.Dispose();
            CN = null;
        }

        #region IDisposable Support
        private bool disposedValue = false; // To detect redundant calls

        protected virtual void Dispose(bool disposing)
        {
            if (!disposedValue)
            {
                if (disposing)
                {
                    // TODO: dispose managed state (managed objects).
                }

                // TODO: free unmanaged resources (unmanaged objects) and override a finalizer below.
                // TODO: set large fields to null.

                disposedValue = true;
            }
        }

        // TODO: override a finalizer only if Dispose(bool disposing) above has code to free unmanaged resources.
        // ~BL_BASE()
        // {
        //   // Do not change this code. Put cleanup code in Dispose(bool disposing) above.
        //   Dispose(false);
        // }

        // This code added to correctly implement the disposable pattern.
        void IDisposable.Dispose()
        {
            // Do not change this code. Put cleanup code in Dispose(bool disposing) above.
            Dispose(true);
            // TODO: uncomment the following line if the finalizer is overridden above.
            // GC.SuppressFinalize(this);
        }
        #endregion
    }
}
