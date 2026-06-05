using Eleccion.Utility.Base;
using System.Text.Json.Serialization;
namespace Eleccion.Model.Seguridad;

[Serializable]
public class ServicioWebModel : ModelBase
{

    [JsonPropertyName("IdTipoPagina")] public int? IdTipoPagina { get; set; }
    [JsonPropertyName("IdPagina")] public int? IdPagina { get; set; }
    [JsonPropertyName("IdPersona")] public int? IdPersona { get; set; }
    [JsonPropertyName("TxDescripcion")] public string? TxDescripcion { get; set; }
    [JsonPropertyName("IdMenu")] public int? IdMenu { get; set; }
    [JsonPropertyName("IdPaginaPadre")] public int? IdPaginaPadre { get; set; }


    [JsonPropertyName("IdArea")] public int? IdArea { get; set; }


    [JsonPropertyName("IdPerfil")] public int? IdPerfil { get; set; }

    [JsonPropertyName("TxControlador")] public string? TxControlador { get; set; }
    [JsonPropertyName("TxAccion")] public string? TxAccion { get; set; }
    [JsonPropertyName("TxMenu")] public string? TxMenu { get; set; }

    [JsonPropertyName("TxOpcion")] public string? TxOpcion { get; set; }
    [JsonPropertyName("NuOrden")] public int? NuOrden { get; set; }
    [JsonPropertyName("TxParametro")] public string? TxParametro { get; set; }

    [JsonPropertyName("TxModuloDescripcion")] public string? TxModuloDescripcion { get; set; }

    [JsonPropertyName("TxArea")] public string? TxArea { get; set; }


}