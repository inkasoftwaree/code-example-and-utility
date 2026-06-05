using Eleccion.Utility.Base;
using System.Text.Json.Serialization;

namespace Eleccion.Model.Seguridad;

[Serializable]
public partial class PermisoModel : ModelBase
{
    [JsonPropertyName("IdPersona")] public int? IdPersona { get; set; }
    [JsonPropertyName("NoUsuario")] public string? NoUsuario { get; set; }
    [JsonPropertyName("NoClave")] public string? NoClave { get; set; }
}

public partial class PermisoModel
{
    [JsonPropertyName("FeExpiracion")] public string? FeExpiracion { get; set; }
    [JsonPropertyName("ModuloUsuario")] public ModuloUsuarioModel? ModuloUsuario { get; set; }
    [JsonPropertyName("ModuloUsuarioCol")] public List<ModuloUsuarioModel>? ModuloUsuarioCol { get; set; }

}