using System.Runtime.Serialization;

namespace Office.Model.Local.Sgd
{
    [Serializable()]
    public partial class DespachoDetModel : BaseModel
    {
        [DataMember(EmitDefaultValue = false, Name = "IdDespachoDet")] public int? IdDespachoDet { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "IdDespachoCab")] public int? IdDespachoCab { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NuAnioDocumento")] public string? NuAnioDocumento { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NuEmisionDocumento")] public string? NuEmisionDocumento { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "FeEmision")] public string? FeEmision { get; set; }
    }
    public partial class DespachoCabModel
    {


    }
}
