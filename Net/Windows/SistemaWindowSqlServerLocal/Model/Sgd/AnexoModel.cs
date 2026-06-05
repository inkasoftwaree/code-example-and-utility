using System.Runtime.Serialization;

namespace Office.Model.Sgd
{
    [Serializable()]
    public partial class AnexoModel : BaseModel
    {
        [DataMember(EmitDefaultValue = false, Name = "NUANIODOCUMENTO")] public string? NUANIODOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NUEMISIONDOCUMENTO")] public string? NUEMISIONDOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NUANEXO")] public string? NUANEXO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "BLDOCUMENTO")] public byte[]? BLDOCUMENTO { get; set; }

    }
    public partial class AnexoModel
    {



    }
}
