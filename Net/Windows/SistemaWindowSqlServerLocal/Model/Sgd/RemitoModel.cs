using System.Runtime.Serialization;

namespace Office.Model.Sgd
{
    [Serializable()]
    public partial class RemitoModel : BaseModel
    {
        [DataMember(EmitDefaultValue = false, Name = "NUTUPAPLAZO")] public int? NUTUPAPLAZO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NUCORRELATIVOEXPEDIENTE")] public string? NUCORRELATIVOEXPEDIENTE { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NUANIODOCUMENTO")] public string? NUANIODOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NUEMISIONDOCUMENTO")] public string? NUEMISIONDOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TIPODOCUMENTO")] public string? TIPODOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "FEEMISION")] public string? FEEMISION { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "FECREACION")] public string? FECREACION { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "FEMODIFICACION")] public string? FEMODIFICACION { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "FEARCHIVO")] public string? FEARCHIVO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "IDEMISIONTIPO")] public string? IDEMISIONTIPO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMISIONTIPO")] public string? TXEMISIONTIPO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMISIONTIPODOCUMENTO")] public string? TXEMISIONTIPODOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMISIONNUMERODOCUMENTO")] public string? TXEMISIONNUMERODOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMISIONDEPENDENCIA")] public string? TXEMISIONDEPENDENCIA { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMISIONPROVEEDOR")] public string? TXEMISIONPROVEEDOR { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMISIONAPELLIDOPATERNO")] public string? TXEMISIONAPELLIDOPATERNO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMISIONAPELLIDOMATERNO")] public string? TXEMISIONAPELLIDOMATERNO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMISIONNOMBRE")] public string? TXEMISIONNOMBRE { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "IDTIPODOCUMENTO")] public string? IDTIPODOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NUDOCUMENTO")] public string? NUDOCUMENTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXASUNTO")] public string? TXASUNTO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NUEXPEDIENTE")] public string? NUEXPEDIENTE { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXESTADODOCUMENTODESTINO")] public string? TXESTADODOCUMENTODESTINO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TXEMPLEADODESTINO")] public string? TXEMPLEADODESTINO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "TI_DES")] public string? TI_DES { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "CO_EMP_DES")] public string? CO_EMP_DES { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "EXISTE_DOC")] public string? EXISTE_DOC { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "EXISTE_ANEXO")] public string? EXISTE_ANEXO { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "NU_DES")] public string? NU_DES { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "CO_PRI")] public string? CO_PRI { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "ES_DOC_REC")] public string? ES_DOC_REC { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "CO_ETIQUETA_REC")] public string? CO_ETIQUETA_REC { get; set; }
        [DataMember(EmitDefaultValue = false, Name = "IN_BUSCA_TEXTO")] public string? IN_BUSCA_TEXTO { get; set; }

    }
    public partial class RemitoModel
    {

        [DataMember(EmitDefaultValue = false, Name = "IdDespachoDet")] public int? IdDespachoDet { get; set; }
       
        public string GetEmisionNumeroDocumento { get {
                return TXEMISIONTIPODOCUMENTO + " " + TXEMISIONNUMERODOCUMENTO;
            }
        }

        public string GetEmisionNombres
        {
            get
            {
                return TXEMISIONNOMBRE + " " + TXEMISIONAPELLIDOPATERNO + " " + TXEMISIONAPELLIDOMATERNO;
            }
        }


        public string GetDocumento
        {
            get
            {
                return TIPODOCUMENTO + " " + NUDOCUMENTO;
            }
        }


    }

    //

}