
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
    public partial class ListaModel : ModelBase
    {
        [BasicAttr][JsonPropertyName("NUORDEN")] public int? NUORDEN { get; set; }
        [BasicAttr][JsonPropertyName("IDLISTA")] public int? IDLISTA { get; set; }
        [BasicAttr][JsonPropertyName("IDELECCION")] public int? IDELECCION { get; set; }
    }

    public partial class ListaModel 
    {
 [JsonPropertyName("TXELECCION")] public string? TXELECCION { get; set; }

        
    }
}