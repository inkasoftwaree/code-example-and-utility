using System.ComponentModel.DataAnnotations;
using System.Text.Json.Serialization;

namespace Office.Model
{
    [Serializable()]
    public class BaseModel
    {
        //GlobalSessionl User { get; set; }
        //**Begin Login**//

        [Key]
        [JsonPropertyName("CoEmpresa")] public int? CoEmpresa { get; set; }
        [JsonPropertyName("CoUsuarioLogin")] public int? CoUsuarioLogin { get; set; }

        //**End Login**//
        //**Begin Audity**//
        [JsonPropertyName("FeCre")] public string? FeCre { get; set; }
        [JsonPropertyName("FlSitReg")] public string? FlSitReg { get; set; }
        [JsonPropertyName("CoEstReg")] public int? CoEstReg { get; set; }
        [JsonPropertyName("NoEstReg")] public string? NoEstReg { get; set; }
        //**End Audity**//

        //**Begin State**//
        [JsonPropertyName("CoEstadoPagina")] public int? CoEstadoPagina { get; set; }
        [JsonPropertyName("NoFuncion")] public string? NoFuncion { get; set; }
        //**End State**//



        //**Begin Ubigeo**//
        [JsonPropertyName("CoDepartamento")] public string? CoDepartamento { get; set; }
        [JsonPropertyName("CoProvincia")] public string? CoProvincia { get; set; }
        [JsonPropertyName("CoDistrito")] public string? CoDistrito { get; set; }
        [JsonPropertyName("CoUbigeo")] public string? CoUbigeo { get; set; }
        [JsonPropertyName("NoDepartamento")] public string? NoDepartamento { get; set; }
        [JsonPropertyName("NoProvincia")] public string? NoProvincia { get; set; }
        [JsonPropertyName("NoDistrito")] public string? NoDistrito { get; set; }
        //**End Ubigeo**//

        //**Begin Paging**//

        private int? _pageSize;
        [JsonPropertyName("PageSize")]
        public int? PageSize
        {

            get
            {
                if (_pageSize == null)
                {
                    return 10;
                }
                else
                {
                    return _pageSize;
                }
            }
            set
            {
                _pageSize = value;
            }
        }

        private int? _pageIndex;
        [JsonPropertyName("PageIndex")]
        public int? PageIndex
        {

            get
            {
                if (_pageIndex == null)
                {
                    return 0;
                }
                else
                {
                    return _pageIndex;
                }
            }
            set
            {
                _pageIndex = value;
            }
        }

        //[JsonPropertyName("PageSize")] public int? PageSize { get; set; }
        //[JsonPropertyName("PageIndex")] public int? PageIndex { get; set; }
        [JsonPropertyName("RowsCount")] public int? RowsCount { get; set; }
        //**End Paging**//


        //Begin: Parametros de la imagenes
        [JsonPropertyName("w")] public int? w { get; set; }// Scale
        [JsonPropertyName("h")] public int? h { get; set; }// Scale
        [JsonPropertyName("scale")] public int? scale { get; set; } // Scale
                                                                    //End: Parametros de la imagenes




    }




}