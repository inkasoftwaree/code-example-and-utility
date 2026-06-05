namespace Office.Utility.Enu
{
    public static class EnuCommon
    {
        public const string Key = "F0CD66FB-0C83-43c6-8921-901412BABCE1";
        public static class BdOracle
        {
            public const string OrgPolV2 = "OrgPolV2";
            public const string OrgPolV2Read = "OrgPolV2Read";
            public const string Mtd = "Mtd";
            public const string MtdRead = "MtdRead";
        }

        public static class BdSqlServer
        {
            public const string Local = "Local";

            public static class Schema
            {
                public const string Sgd = "sgd";
            }
        }


        public static List<int> RandomListUnica = new List<int>();


        public static class LinkTarget
        {
            public const int Blank = 0;
            public const int Self = 1;
            public const int Top = 2;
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

        public static class CoEstadoPagina
        {
            public const int None = 0;
            public const int Nuevo = 1;
            public const int Edicion = 2;
            public const int Preliminar = 3;
            public const int Insert = 4;
            public const int FirstNew = 5;
            public const int Delete = 6;
            //public const int Delete = 7;
        }

        public static class CoTipoMensaje
        {
            public const int Exito = 1;
            public const int Informacion = 2;
            public const int Advertencia = 3;
            public const int Peligro = 4;
        }


        // Agrupados por Area


        //Otros//

        public static class CoEnviarA
        {
            public const int CarpetaDocumento = 1;
            public const int CarpetaTemporal = 2;
            public const int BaseDatos = 3;
        }


    }




}

