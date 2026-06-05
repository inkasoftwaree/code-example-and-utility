
using Eleccion.Utility.Base;
using System.Text.Json.Serialization;
using static Eleccion.Utility.Global.Glo;
///<summary>
///
///</summary>
///<remarks>
///</remarks>
///<history>
/// t[Jonatan Abregu]	21/10/2022	Created
///</history>
namespace Eleccion.Model.Eleccion
{
    [Serializable()]
    public partial class TachaModel : ModelBase
    {
        [BasicAttr][JsonPropertyName("IDELECCION")] public int? IDELECCION { get; set; }
        [BasicAttr][JsonPropertyName("IDTACHA")] public int? IDTACHA { get; set; }
        [BasicAttr][JsonPropertyName("IDCANDIDATO")] public int? IDCANDIDATO { get; set; }
        [BasicAttr][JsonPropertyName("IDMOTIVO")] public int? IDMOTIVO { get; set; }
        [BasicAttr][JsonPropertyName("IDLISTA")] public int? IDLISTA { get; set; }
        [BasicAttr][JsonPropertyName("IDTIPOTACHA")] public int? IDTIPOTACHA { get; set; }
    }
    public partial class TachaModel 
    {
        [JsonPropertyName("TXELECCION")] public string? TXELECCION { get; set; }
        [JsonPropertyName("TXMOTIVOCANDIDATO")] public string? TXMOTIVOCANDIDATO { get; set; }
        [JsonPropertyName("TXMOTIVOLISTA")] public string? TXMOTIVOLISTA { get; set; }
        [JsonPropertyName("TXTIPOTACHA")] public string? TXTIPOTACHA { get; set; }

        [BasicAttr][JsonPropertyName("NUORDEN")] public int? NUORDEN { get; set; }

    }
  
}