using Eleccion.Utility.Base;
using System.Text.Json.Serialization;

namespace Eleccion.Model.Seguridad;

[Serializable]
public class MenuModel : ModelBase
{
    [JsonPropertyName("NuOrden")] public int? NuOrden { get; set; }
    [JsonPropertyName("IdMenu")] public int? IdMenu { get; set; }
    [JsonPropertyName("TxMenu")] public string? TxMenu { get; set; }
    [JsonPropertyName("IdPersona")] public int? IdPersona { get; set; }
    [JsonPropertyName("PaginalCol")] public List<PaginaModel>? PaginalCol { get; set; }
    [JsonPropertyName("TxModuloDescripcion")] public string? TxModuloDescripcion { get; set; }
    [JsonPropertyName("IdPerfil")] public int? IdPerfil { get; set; }

}