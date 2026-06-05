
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
    public class EleccionCargoModel : ModelBase
    {
        [BasicAttr][JsonPropertyName("IDELECCIONCARGO")] public int? IDELECCIONCARGO { get; set; }
        [BasicAttr][JsonPropertyName("IDCARGO")] public int? IDCARGO { get; set; }
        [BasicAttr][JsonPropertyName("IDELECCION")] public int? IDELECCION { get; set; }
    }
}