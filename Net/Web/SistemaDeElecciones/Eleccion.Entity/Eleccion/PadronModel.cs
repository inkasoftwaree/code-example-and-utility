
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
    public partial class PadronModel : ModelBase
    {
      
        [BasicAttr][JsonPropertyName("IDPADRON")] public int? IDPADRON { get; set; }
        [BasicAttr][JsonPropertyName("IDELECCION")] public int? IDELECCION { get; set; }
       
    }
    public partial class PadronModel 
    {
        [BasicAttr][JsonPropertyName("TXELECCION")] public string? TXELECCION { get; set; }

    }
}