using Eleccion.Utility.Base;
using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;

namespace Eleccion.Model.Seguridad;


[Serializable]
public partial class UsuarioModel : ModelBase
{  
    [JsonPropertyName("TxNombre")] public string? TxNombre { get; set; }
    [JsonPropertyName("TxApellidoP")] public string? TxApellidoP { get; set; }
    [JsonPropertyName("TxApellidoM")] public string? TxApellidoM { get; set; }
  
}

public partial class UsuarioModel
{
    #region Field join table primary
    [JsonPropertyName("NoNombreCompleto")] public string? NoNombreCompleto => TxNombre != null ? string.Concat(TxNombre, " ", TxApellidoP, " ", TxApellidoM) : null;
  


    #endregion





}