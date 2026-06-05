using System.Runtime.Serialization;
using System.Text.Json.Serialization;

namespace Eleccion.Utility.Base;

[Serializable()]
[DataContract()]
public class ModelBase : IDisposable
{
    [JsonPropertyName("NUDOCUMENTO")] public string? NUDOCUMENTO { get; set; }
    [JsonPropertyName("TXAPELLIDOP")] public string? TXAPELLIDOP { get; set; }
    [JsonPropertyName("TXNOMBRE")] public string? TXNOMBRE { get; set; }
    [JsonPropertyName("TXAPELLIDOM")] public string? TXAPELLIDOM { get; set; }
    [JsonPropertyName("IdEstadoPagina")] public int? IdEstadoPagina { get; set; }
    [JsonPropertyName("TxFuncion")] public string? TxFuncion { get; set; }
    [JsonPropertyName("IdEstReg")] public int? IdEstReg { get; set; }
    [JsonPropertyName("IdUsuario")] public int? IdUsuario { get; set; }

    [JsonPropertyName("TxNombreCompleto")] public string? TxNombreCompleto => TXNOMBRE != null ? string.Concat(TXNOMBRE, " ", TXAPELLIDOP, " ", TXAPELLIDOM) : null;


    private int? _pageSize;
    [JsonPropertyName("PageSize")]
    public int? PageSize
    {
        get
        {
            if (_pageSize == null)
                return 10;
            return _pageSize;
        }
        set => _pageSize = value;
    }

    private int? _pageIndex;
    [JsonPropertyName("PageIndex")]
    public int? PageIndex
    {
        get
        {
            if (_pageIndex == null)
                return 0;
            return _pageIndex;
        }
        set => _pageIndex = value;
    }


    private bool disposed = false;
    public void Dispose()
    {
        Dispose(true);
        GC.SuppressFinalize(this);
    }
    protected virtual void Dispose(bool disposing)
    {
        if (disposed) return;

        if (disposing)
        {

        }
        disposed = true;
    }

    ~ModelBase() { Dispose(false); }



}
