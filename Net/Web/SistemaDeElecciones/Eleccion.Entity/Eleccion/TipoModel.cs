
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
    public partial class TipoModel : ModelBase
    {
        [BasicAttr][JsonPropertyName("IDGRUPO")] public int? IDGRUPO { get; set; }
        [JsonPropertyName("TXDESCRIPCION")] public string? TXDESCRIPCION { get; set; }
        [BasicAttr][JsonPropertyName("NUORDEN")] public int? NUORDEN { get; set; }
        [JsonPropertyName("TXTIPO")] public string? TXTIPO { get; set; }
        [BasicAttr][JsonPropertyName("IDTIPO")] public int? IDTIPO { get; set; }
        [JsonPropertyName("TXVALOR")] public string? TXVALOR { get; set; }
        [JsonPropertyName("TXSIGLA")] public string? TXSIGLA { get; set; }

        [BasicAttr][JsonPropertyName("FlDefault")] public int? FlDefault { get; set; }





    }

    public partial class TipoModel : ModelBase
    {
        [JsonPropertyName("TXSUBTIPO")] public string? TXSUBTIPO { get; set; }
        [JsonPropertyName("IDSUBTIPO")] public int? IDSUBTIPO { get; set; }
    }

}