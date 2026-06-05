using Oracle.ManagedDataAccess.Client;

namespace Eleccion.Utility.Base;
public class BusinessBase : IDisposable
{
    // PARA DETECTAR LLAMADAS REDUNDANTES
    private DataBase _dataBase;

    private bool disposedValue = false;
    protected virtual void Dispose(bool disposing)
    {
        if (!disposedValue)
        {

            if (disposing)
            {
                _dataBase.Dispose();
                _dataBase = null;
                // TODO: Liberar otro estado (objetos administrados).
            }

            // TODO: Liberar su propio estado (objetos no administrados).
            // TODO: Establecer campos grandes como Null.
        }
        disposedValue = true;
    }


    public void Dispose()
    {
        Dispose(true);
        GC.SuppressFinalize(this);
    }


    public BusinessBase()
    {
        _dataBase = new DataBase();
    }

    public string EsquemaDefault
    {
        get { return _dataBase.EsquemaDefault; }
    }
    //public string TxEsquemaSgd
    //{
    //    get { return _DA_BASE.TxEsquemaSgd; }
    //}
    public void pCerrarDr(OracleConnection? cn, OracleDataReader? dr)
    {
        if (dr != null)
        {
            if (dr.IsClosed == false)
            {
                dr.Close();
            }
            dr.Dispose();
            dr = null;
        }
        cn.Close();
        cn.Dispose();
        cn = null;
    }
}

