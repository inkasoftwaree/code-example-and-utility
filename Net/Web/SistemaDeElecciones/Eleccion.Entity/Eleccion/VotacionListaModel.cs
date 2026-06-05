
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
    public class VotacionListaModel : ModelBase
    {
        [BasicAttr][JsonPropertyName("IDVOTACIONLISTA")] public int? IDVOTACIONLISTA { get; set; }
        [BasicAttr][JsonPropertyName("IDLISTA")] public int? IDLISTA { get; set; }
        [BasicAttr][JsonPropertyName("IDELECCION")] public int? IDELECCION { get; set; }
        [BasicAttr][JsonPropertyName("IDCANDIDATO")] public int? IDCANDIDATO { get; set; }
    }
}