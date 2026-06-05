using Eleccion.Utility.Base;
using System.Text.Json.Serialization;

namespace Eleccion.Model.Seguridad;

[Serializable]
public partial class ModuloUsuarioModel : ModelBase
{
    [JsonPropertyName("IdModulo")] public int? IdModulo { get; set; }
    [JsonPropertyName("IdModuloUsuario")] public int? IdModuloUsuario { get; set; }
    [JsonPropertyName("IdPerfil")] public int? IdPerfil { get; set; }
    [JsonPropertyName("IdPersona")] public int? IdPersona { get; set; }
    [JsonPropertyName("FeExpiracion")] public string? FeExpiracion { get; set; }
    [JsonPropertyName("TxPerfil")] public string? TxPerfil { get; set; }
    [JsonPropertyName("TxArea")] public string? TxArea { get; set; }
    [JsonPropertyName("NuOrden")] public int? NuOrden { get; set; }
    [JsonPropertyName("TxConfiguracion")] public string? TxConfiguracion { get; set; }
    [JsonPropertyName("MenuCol")] public List<MenuModel>? MenuCol { get; set; }
    [JsonPropertyName("TxModuloDescripcion")] public string? TxModuloDescripcion { get; set; }


}

public partial class ModuloUsuarioModel
{
    [JsonPropertyName("TxModulo")] public string? TxModulo { get; set; }
}