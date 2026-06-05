
using Eleccion.Utility.Global;

namespace Eleccion.Utility.Base;


//public static class Conexion
//{
//    public static string GetConexionBaseDatos(string esquema, string key)
//    {

//        // return "Data Source=deopelec;User Id=orgpolv2;Password=desarrollo;"; 
//        string? tx_conexion = null;
//        //if (HttpRuntime.Cache[esquema] == null)
//        //{
//        //    //tx_conexion = ConfigurationManager.ConnectionStrings[TX_ESQUEMA].ToString();
//        //    //HttpRuntime.Cache.Insert(TX_ESQUEMA, tx_conexion, null, DateTime.Now.AddHours(12), TimeSpan.Zero, System.Web.Caching.CacheItemPriority.High, null);
//        //    string esquemaSEBD = Configuration. .GetConnectionString( System.Configuration.ConfigurationManager.AppSettings["ESQUEMA_SEBD"].ToString();
//        //    //tx_conexion = JNE.UTILITARIO.Encriptar_Desencriptar.DecryptTripleDES(new SEGBD().GetConnectionString(TX_ESQUEMA), KEY);
//        //    tx_conexion = JNE.UTILITARIO.Encriptar_Desencriptar.DecryptTripleDES(new SEGBD().GetConnectionString(esquemaSEBD), key);
//        //    HttpRuntime.Cache.Insert(TX_ESQUEMA, tx_conexion, null, DateTime.Now.AddHours(12), TimeSpan.Zero, System.Web.Caching.CacheItemPriority.High, null);
//        //}
//        //else
//        //{
//        //    tx_conexion = HttpRuntime.Cache[esquema].ToString();
//        //}
//        // SACAR ESTA LINEA DE COMANDO
//        //tx_conexion = "Data Source=deopelec;User Id=orgpolv2;Password=desarrollo;";

//        tx_conexion = ConfigurationManager.AppSettings[esquema].Text();
//        return tx_conexion;

//    }

//}
public class DataBase : IDisposable
{


    private OracleEntity _oracleHelper;
    //CLAVE PARA LA ENCRIPTAR/DESCENCRIPTAR LA CADENA DE CONEXION
    //public const string KEY = "F0CD66FB-0C83-43c6-8921-901412BABCE1";

    //private string _TxEsquemaSgd = "CNIDOSGD";

    public string EsquemaDefault
    {
        get { return Cripto.Cn(Enu.Bd.Esquema.Default, Enu.Bd.Key); }
    }

    //public string TxEsquemaSgd
    //{
    //    get { return CO_Constante.GetConexionBaseDatos(_TxEsquemaSgd, CO_Constante.KEY); }
    //}

    public OracleEntity OracleHelper
    {
        get { return _oracleHelper; }
        set { _oracleHelper = value; }
    }


    private bool disposedValue = false;
    protected virtual void Dispose(bool disposing)
    {
        if (!disposedValue)
        {
            if (disposing)
            {

                _oracleHelper.Dispose();
                _oracleHelper = null;
            }

            // TODO: Liberar su propio estado (objetos no administrados).
            // TODO: Establecer campos grandes como Null.
        }
        disposedValue = true;
    }


    // Visual Basic agrega este c�digo para implementar correctamente el modelo descartable.
    public void Dispose()
    {
        // No cambie este código. Coloque el c�digo de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(true);
        GC.SuppressFinalize(this);
    }



    public DataBase()
    {
        _oracleHelper = new OracleEntity();// Oracle_Entity("CnOrgPolV2", "");
    }


}

