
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
    public partial class EleccionModel : ModelBase
    {
        [BasicAttr][JsonPropertyName("IDELECCION")] public int? IDELECCION { get; set; }
        [JsonPropertyName("TXELECCION")] public string? TXELECCION { get; set; }
        [JsonPropertyName("FEELECCION")] public string? FEELECCION { get; set; }
       [JsonPropertyName("FLDEFAULT")] public int? FLDEFAULT { get; set; }
    }

    public partial class EleccionModel 
    {
     
        [JsonPropertyName("ListaLst")] public List<ListaModel>? ListaLst { get; set; }
    }
}