using Microsoft.Extensions.Configuration;
using Oracle.ManagedDataAccess.Client;
//using System.Configuration;
using System.Runtime.Caching;
using System.Security.Cryptography;

namespace Eleccion.Utility.Global
{
    public static class Cripto
    {
        //public static string DesencriptarCN(string _TXESQUEMA)
        //{
        //    return System.Configuration.ConfigurationManager.AppSettings[_TXESQUEMA].ToString();
        //}


        public static string Cn(string esquema, string key)
        {

            if (OracleConfiguration.OracleDataSources[Enu.Bd.Descriptor.Default].EsNulo())
            {
                string descriptor = new ConfigurationBuilder().AddJsonFile("appsettings.json").Build().GetSection("Descriptor")[Enu.Bd.Descriptor.Default];
                OracleConfiguration.OracleDataSources.Add(Enu.Bd.Descriptor.Default, descriptor);

            }

            ObjectCache cacheName = MemoryCache.Default;
            CacheItemPolicy policy = new CacheItemPolicy();
            policy.Priority = CacheItemPriority.Default;
            policy.AbsoluteExpiration = DateTimeOffset.Now.AddHours(5);
            string? txConexion = cacheName[esquema] as string;

            if (txConexion == null)
            {
                txConexion = DecryptTripleDES(new ConfigurationBuilder().AddJsonFile("appsettings.json").Build().GetSection("ConnectionStrings")[esquema], key);
                cacheName.Set(esquema, txConexion, policy);
                //HttpRuntime.Cache.Insert(esquema, tx_conexion, null, DateTime.Now.AddHours(12), TimeSpan.Zero, System.Web.Caching.CacheItemPriority.High, null);
            }
            //else
            //{
            //    txConexion = HttpRuntime.Cache[esquema].ToString();
            //}

            return txConexion;
        }


        public static string EncryptTripleDES(string sIn, string key)
        {
            var DES = new TripleDESCryptoServiceProvider();
            var hashMD5 = new MD5CryptoServiceProvider();
            // Compute the MD5 hash.
            DES.Key = hashMD5.ComputeHash(System.Text.Encoding.ASCII.GetBytes(key));
            // Set the cipher mode.
            DES.Mode = CipherMode.ECB;
            // Create the encryptor.
            var DESEncrypt = DES.CreateEncryptor();
            // Get a byte array of the string.
            var Buffer = System.Text.Encoding.ASCII.GetBytes(sIn);
            // Transform and return the string.
            return Convert.ToBase64String(DESEncrypt.TransformFinalBlock(Buffer, 0, Buffer.Length));
        }

        public static string DecryptTripleDES(string sOut, string key)
        {
            return sOut;

            var DES = new TripleDESCryptoServiceProvider();
            var hashMD5 = new MD5CryptoServiceProvider();

            // Compute the MD5 hash.
            DES.Key = hashMD5.ComputeHash(System.Text.Encoding.ASCII.GetBytes(key));
            // Set the cipher mode.
            DES.Mode = CipherMode.ECB;
            // Create the decryptor.
            var DESDecrypt = DES.CreateDecryptor();
            var Buffer = Convert.FromBase64String(sOut);
            // Transform and return the string.
            return System.Text.Encoding.ASCII.GetString(DESDecrypt.TransformFinalBlock(Buffer, 0, Buffer.Length));
        }
    }
}
