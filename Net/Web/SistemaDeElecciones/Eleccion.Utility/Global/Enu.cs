namespace Eleccion.Utility.Global;
public static class Enu
{
    public static readonly string GLOBAL_NAME_SESSION_MESSAGE = AppDomain.CurrentDomain.FriendlyName + "Mensaje";
    public static readonly string GLOBAL_NAME_SESSION_CREDENTIAL = AppDomain.CurrentDomain.FriendlyName + "Session";
    public static readonly string GLOBAL_NAME_SESSION_MENU = AppDomain.CurrentDomain.FriendlyName + "Menu";
    public static bool GLOBAL_IS_AJAX = false;

    public static string UrlLogoDarkEmpresa = "_content/ResxElec/assetscustom/image/logo/logo-dark.png";
    public static string UrlLogoLigthEmpresa = "_content/ResxElec/assetscustom/image/logo/logo-light.png";
    //~/assetscustom/image/logo/logo-light.png
    public static string UrlFotoUsuario = "_content/ResxElec/assetscustom/image/avatar/blank.png";
    public static class Bd
    {
        public static class Descriptor
        {
            public const string Default = "opelec";
        }

        public static class Esquema
        {
            public const string Default = "JneElecInterno";
        }

        public const string Key = "";
    }

    public static class IconConfig
    {
        //public static class Type
        //{
        //    public static class General
        //    {
        //        public const int Gen021 = 1; //gen021.svg//Search
        //        public const int Gen005 = 2;  //gen005.svg//File
        //        public const int Gen025 = 3;  //gen025.svg//Menu
        //    }
        //    public static class Arros
        //    {
        //        public const int Arr079 = 4; //arr079.svg //Arrow
        //        public const int Arr066 = 5; //arr066.svg //Arrow

        //    }
        //    public static class Coding
        //    {
        //        public const int Cod003 = 6; //cod003.svg //
        //        public const int Cod004 = 7; //cod004.svg

        //    }

        //    public static class Comunication
        //    {
        //        public const int Com008 = 7; //com008.svg //Clip

        //    }
        //}
        public static class Size
        {
            public const int _1 = 1;
            public const int _2 = 2;
            public const int _3 = 3;
            public const int _4 = 4;
            public const int _5 = 5;
            public const int _6 = 6;
            public const int _7 = 7;
            public const int _8 = 8;
            public const int _9 = 9;
            public const int _10 = 10;
            public const int Base = 11;
            public const int Fluid = 12;

            public const int _2x = 13;
            public const int _2qx = 14;
            public const int _2hx = 15;
            public const int _2tx = 16;
            public const int _3x = 17;
            public const int _3qx = 18;
            public const int _3hx = 19;
            public const int _3tx = 20;
            public const int _4x = 21;
            public const int _4qx = 22;
            public const int _4hx = 23;
            public const int _4tx = 24;
            public const int _5x = 25;
            public const int _5qx = 26;
            public const int _5hx = 27;
            public const int _5tx = 28;
        }

        public static class Color
        {
            public const int White = 1;
            public const int Primary = 2;
            public const int Secondary = 3;
            public const int Light = 4;
            public const int Success = 5;
            public const int Info = 6;
            public const int Warning = 7;
            public const int Danger = 8;
            public const int Dark = 9;
            public const int Muted = 10;
            public const int Gray100 = 11;
            public const int Gray200 = 12;
            public const int Gray300 = 13;
            public const int Gray400 = 14;
            public const int Gray500 = 15;
            public const int Gray600 = 16;
            public const int Gray700 = 17;
            public const int Gray800 = 18;
            public const int Gray900 = 19;
        }
    }
    public static class LinkTarget
    {
        public const int Blank = 0;
        public const int Self = 1;
        public const int Top = 2;
    }

    public static class TipoBoton
    {
        public const int Nuevo = 1;
        public const int Graba = 2;
        public const int Elimina = 3;
        public const int Busca = 4;
        public const int Reporte = 5;
        public const int Salir = 6;
        public const int Refresca = 7;
        public const int Ejecuta = 8;
        public const int Edita = 9;
        public const int Adjunto = 10;

        public const int Mas = 11;
        public const int Menos = 12;

        public const int Exportar = 13; //Sin Icono

        public const int Traspaso = 14;

        public const int Seleccion = 15;

        public const int Check = 16;
        //public const int Activo = 17;
        //public const int Inactivo = 18;

        public const int Separator = 19;

        public const int Link = 20;

        //public const int LinkSelf = 20;
        //public const int LinkBlank = 21;

        public const int Question = 22;

        public const int ToggleOff = 23;
        public const int ToggleOn = 24;

        public const int Filter = 25;
        public const int Reset = 26;

        public const int TitleHeader = 27;
    }
    public static class ButtonSize
    {
        public const int BtnLg = 1;
        public const int BtnStandart = 2;
        public const int BtnSmall = 3;
        public const int BtnIcon = 4;
        public const int OnlyIcon = 5;
    }

    public static class Alineacion
    {
        public const int Derecho = 1;
        public const int Izquierdo = 2;
    }
    public static class TypeButton
    {
        public const int Button = 1;
        public const int Submit = 2;
        public const int Reset = 3;
    }
    public static class FormatoFecha
    {
        public const int SoloFecha = 1;
        public const int SoloHora = 2;
        public const int FechaYHora = 3;
        public const int FechaNombre = 4;
        public const int FechaYHoraNombre = 5;
        public const int MesNombre = 6;
        public const int DiaNombre = 7;
        public const int DiaNumero = 8;
        public const int AditionHora = 9;

        public const int MesAnio = 10;
        //public const int FechaYHora24 = 9;
    }

    public static class EstadoPagina
    {
        public const int None = 0;
        public const int Nuevo = 1;
        public const int Edicion = 2;
        public const int Preliminar = 3;
        public const int Insert = 4;
        public const int FirstNew = 5;
    }


    public static class TipoMensaje
    {
        public const int Exito = 1;
        public const int Informacion = 2;
        public const int Advertencia = 3;
        public const int Peligro = 4;
    }

    public static class EnviarA
    {
        public const int CarpetaDocumento = 1;
        public const int CarpetaTemporal = 2;
        public const int BaseDatos = 3;
    }

    public static class Tipo
    {

//        3	Motivo Tacha Candidato
//2	Motivo Tacha Lista
//1	Cargos Candidato


        public static readonly int Ninguno = 0;
        public static readonly int CargoCandidato = 1;
        public static readonly int MotivoTachaLista = 2;
        public static readonly int MotivoTachaCandidato = 3;
        public static class IdTipoArchivo
        {

        }




    }

}



