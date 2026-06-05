using System.Text.Json.Serialization;

namespace Eleccion.Model.Seguridad;

[Serializable]
public class GlobalCredentialModel
{
    [JsonPropertyName("IdUsuario")] public int? IdUsuario { get; set; }
    [JsonPropertyName("TxUsuario")] public string? TxUsuario { get; set; }
    [JsonPropertyName("TxPersona")] public string? TxPersona { get; set; }
    [JsonPropertyName("TxApellidoP")] public string? TxApellidoP { get; set; }
    [JsonPropertyName("TxApellidoM")] public string? TxApellidoM { get; set; }

    [JsonPropertyName("NoEmpresa")] public string? NoEmpresa { get; set; }
    [JsonPropertyName("Token")] public GlobalCredentialTokenModel? Token { get; set; }

}

[Serializable]
public class GlobalCredentialTokenModel
{
    [JsonPropertyName("NoToken")] public string? NoToken { get; set; }
    [JsonPropertyName("NoRefresh")] public string? NoRefresh { get; set; }
    [JsonPropertyName("FeExpiration")] public long? FeExpiration { get; set; }
    [JsonPropertyName("FeIssued")] public long? FeIssued { get; set; }
}



