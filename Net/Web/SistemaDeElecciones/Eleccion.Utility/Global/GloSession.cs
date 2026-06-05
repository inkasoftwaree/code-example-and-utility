using Microsoft.AspNetCore.Http;
using System.Text;

namespace Eleccion.Utility.Global;

public static partial class Glo
{
    public static void Set<T>(this ISession session, string key, T? value)
    {
        if (value != null)
        {
            var bytes = Encoding.ASCII.GetBytes(value.Serializa());
            session.Set(key, bytes);
        }
    }

    public static T? Get<T>(this ISession session, string key)
    {
        string? value = null;
        bool b = session.TryGetValue(key, out var bytes);
        if (b) value = Encoding.ASCII.GetString(bytes);
        return value == null ? default : value.Deserializa<T>();
    }

    //public static List<T>? SesionGets<T>(this ISession session, string key)
    //{
    //    string? value = null;
    //    var b = session.TryGetValue(key, out var bytes);
    //    if (b) value = Encoding.ASCII.GetString(bytes);
    //    return value == null ? default : value.Deserializa<T>();
    //    //string value = session.GetString(key);
    //    //return value == null ? default : value.DeserializaLista<T>();
    //}


    public static T? ByteToObject<T>(this byte[]? bytee)
    {
        string? value = Encoding.ASCII.GetString(bytee);
        return value == null ? default : value.Deserializa<T>();
    }

    //public static T? ByteToObject<T>(this byte[] bytee)
    //{       
    //    string? value = Encoding.ASCII.GetString(bytee);
    //    return value == null ? default : value.Deserializa<T>();
    //}

    //public static List<T>? SesionGetAndRemove<T>(this ISession session, string key)
    //{
    //    string? value = null;
    //    var b = session.TryGetValue(key, out var bytes);
    //    if (b) value = Encoding.ASCII.GetString(bytes);
    //    session.Remove(key);
    //    return value == null ? default : value.DeserializaLista<T>();
    //    //string value = session.GetString(key);
    //    //session.Remove(key);
    //    //return value == null ? default : value.DeserializaLista<T>();
    //}


    public static T? GetAndRemove<T>(this ISession session, string key)
    {
        string? value = null;
        byte[]? bytes;
        var b = session.TryGetValue(key, out bytes);
        if (b) value = Encoding.ASCII.GetString(bytes);
        session.Remove(key);
        return value == null ? default : value.Deserializa<T>();

        //string value = session.GetString(key);
        //session.Remove(key);
        //return value == null ? default(T) : value.Deserializa<T>();
    }
}