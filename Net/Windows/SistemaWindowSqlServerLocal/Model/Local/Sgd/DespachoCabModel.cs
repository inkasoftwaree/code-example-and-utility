using System.Runtime.Serialization;

namespace Office.Model.Local.Sgd
{
    [Serializable()]
    public partial class DespachoCabModel : BaseModel
    {
        [DataMember(EmitDefaultValue = false, Name = "IdDespachoCab")] public int? IdDespachoCab { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "FeDespacho")] public string? FeDespacho { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "IdEntrega")] public int? IdEntrega { get; set; }
    }
    public partial class DespachoCabModel
    {



    }
}
