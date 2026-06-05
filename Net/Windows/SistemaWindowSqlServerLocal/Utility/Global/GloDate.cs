using Office.Utility.Enu;
using System.Globalization;
using System.Text;

namespace Office.Utility.Global
{
    public static partial class Glo
    {
        private static readonly string[] MesCol = {
            "Enero",
            "Febrero",
            "Marzo",
            "Abril",
            "Mayo",
            "Junio",
            "Julio",
            "Agosto",
            "Septiembre",
            "Octubre",
            "Noviembre",
            "Diciembre"
        };
        //public static string[] MesCol = p;


        private static string[] GetHoraYMeridiano(string Hh)
        {
            if (Hh.Num() >= 0 && Hh.Num() < 11)
            {
                return new string[] { Hh, "am" };
            }
            else if (Hh.Num() == 12)
            {
                return new string[] { Hh, "am" };
            }
            else
            {
                return new string[] { (Hh.Num() - 12).CerosIzquierda(2), "pm" };
            }

            //// if (Hh.Equals("12") == true) Meridiano = "pm";
            // if (Hh.Equals("13") == true) { Hh = "01"; Meridiano = "pm"; }
            // if (Hh.Equals("14") == true) { Hh = "02"; Meridiano = "pm"; }
            // if (Hh.Equals("15") == true) { Hh = "03"; Meridiano = "pm"; }
            // if (Hh.Equals("16") == true) { Hh = "04"; Meridiano = "pm"; }
            // if (Hh.Equals("17") == true) { Hh = "05"; Meridiano = "pm"; }
            // if (Hh.Equals("18") == true) { Hh = "06"; Meridiano = "pm"; }
            // if (Hh.Equals("19") == true) { Hh = "07"; Meridiano = "pm"; }
            // if (Hh.Equals("20") == true) { Hh = "08"; Meridiano = "pm"; }
            // if (Hh.Equals("21") == true) { Hh = "09"; Meridiano = "pm"; }
            // if (Hh.Equals("22") == true) { Hh = "10"; Meridiano = "pm"; }
            // if (Hh.Equals("23") == true) { Hh = "11"; Meridiano = "pm"; }
            // if (Hh.Equals("00") == true) { Hh = "12"; }
            // //string[] a = new string[] { Hh, Meridiano };
            // return new string[] { "", ""};
        }
        //yyyy
        //MM
        //dd
        public static string? FechaBd(this object XobjValue, string? NoHora = null)
        {
            //2021-03-20T20:16
            string? NoHoraTmp = null;

            if (XobjValue.EsNulo()) { return null; }

            string NoFecha = XobjValue.Text();

            if (NoFecha.Length == 7)
            {
                NoFecha = XobjValue.Text().Replace("-", "");
                NoHoraTmp = NoHora;
            }
            else if (NoFecha.Length == 10)
            {
                NoFecha = XobjValue.Text().Replace("-", "");
                NoHoraTmp = NoHora;
            }
            else if (NoFecha.Length == 8)
            {
                NoFecha = XobjValue.Text().Replace("-", "");
                NoHoraTmp = NoHora;
            }
            else if (NoFecha.Length == 16)
            {
                if (NoFecha.IndexOf("T", 0) > -1)
                {
                    string[] a = XobjValue.Text().Replace("-", "").Split("T");
                    NoFecha = a[0];
                    NoHoraTmp = a[1];//.HoraBd(); ;

                }
                else
                {
                    NoFecha = XobjValue.Text().Replace("-", "");
                }
            }
            else
            {
                return null;
            }


            if (NoHoraTmp.NoNulo())
            {
                NoHoraTmp = NoHoraTmp.HoraBd();
            }
            else
            {
                NoHoraTmp = null;
            }
            return string.Concat(NoFecha, NoHoraTmp);
        }
        public static string? HoraBd(this object XobjValue)
        {
            if (XobjValue.EsNulo()) { return null; }
            if ((XobjValue.ToString() ?? "").Text().Length == 5)
            {
                return (XobjValue.ToString() ?? "").Text().Replace(":", "") + "00";
            }
            return null;
        }

        public static DateTime FechaUtc(this long? unixTimeStamp)
        {
            // Unix timestamp is seconds past epoch
            DateTime dtDateTime = new(1970, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc);
            dtDateTime = dtDateTime.AddSeconds(unixTimeStamp ?? default);
            return dtDateTime;
        }



        public static string? SubtractionDateTime(this string Date1, string Date2)
        {
            if (Date1.EsNulo() || Date2.EsNulo()) { return null; }


            if (Date1.ToString().Trim().Length == 14 && Date2.ToString().Trim().Length == 6)
            {
                Date2 = Date1.ToString().Substring(0, 8) + Date2;
            }


            string YyyyI = "0000", MmI = "00", DdI = "00", HhI = "00", MiI = "00", SsI = "00";
            string YyyyF = "0000", MmF = "00", DdF = "00", HhF = "00", MiF = "00", SsF = "00";


            if (Date1.ToString().Trim().Length == 8)
            {
                YyyyI = Date1.ToString().Substring(0, 4);
                MmI = Date1.ToString().Substring(4, 2);
                DdI = Date1.ToString().Substring(6, 2);
            }
            else if (Date1.ToString().Trim().Length == 14)
            {
                YyyyI = Date1.ToString().Substring(0, 4);
                MmI = Date1.ToString().Substring(4, 2);
                DdI = Date1.ToString().Substring(6, 2);

                HhI = Date1.ToString().Substring(8, 2);
                MiI = Date1.ToString().Substring(10, 2);
                SsI = Date1.ToString().Substring(12, 2);
            }
            else if (Date1.ToString().Trim().Length == 6)
            {
                HhI = Date1.ToString().Substring(0, 2);
                MiI = Date1.ToString().Substring(2, 2);
                SsI = Date1.ToString().Substring(4, 2);

            }

            if (Date2.ToString().Trim().Length == 8)
            {
                YyyyF = Date2.ToString().Substring(0, 4);
                MmF = Date2.ToString().Substring(4, 2);
                DdF = Date2.ToString().Substring(6, 2);
            }
            else if (Date2.ToString().Trim().Length == 14)
            {
                YyyyF = Date2.ToString().Substring(0, 4);
                MmF = Date2.ToString().Substring(4, 2);
                DdF = Date2.ToString().Substring(6, 2);

                HhF = Date2.ToString().Substring(8, 2);
                MiF = Date2.ToString().Substring(10, 2);
                SsF = Date2.ToString().Substring(12, 2);
            }
            else if (Date2.ToString().Trim().Length == 6)
            {
                HhF = Date2.ToString().Substring(0, 2);
                MiF = Date2.ToString().Substring(2, 2);
                SsF = Date2.ToString().Substring(4, 2);

            }

            DateTime Dat1 = new(int.Parse(YyyyI), int.Parse(MmI), int.Parse(DdI), int.Parse(HhI), int.Parse(MiI), int.Parse(SsI));
            DateTime Dat2 = new(int.Parse(YyyyF), int.Parse(MmF), int.Parse(DdF), int.Parse(HhF), int.Parse(MiF), int.Parse(SsF));

            TimeSpan Diff_dates = Dat2.Subtract(Dat1);
            StringBuilder sb = new StringBuilder();
            if (Diff_dates.Days > 0)
            {
                sb.Append(Diff_dates.Days + " dia(s) ");
            }

            if (Diff_dates.Hours > 0)
            {
                sb.Append(Diff_dates.Hours + " hr.(s) ");
            }

            if (Diff_dates.Minutes > 0)
            {
                sb.Append(Diff_dates.Minutes + " min.(s) ");
            }

            return sb.ToString();

        }

        public static string? FechaHora(this string XobjValue, int CoFormatoFecha = EnuCommon.FormatoFecha.SoloFecha)
        {
            if (XobjValue.EsNulo()) { return null; }

            string? Yyyy, Mm, Dd, Hh, Mi, Ss, MmNombre, DdNombre;//, Meridiano = "am";

            if (CoFormatoFecha == EnuCommon.FormatoFecha.SoloFecha)
            {
                if (XobjValue.ToString().Trim().Length >= 8)
                {
                    Yyyy = XobjValue.ToString().Substring(0, 4);
                    Mm = XobjValue.ToString().Substring(4, 2);
                    Dd = XobjValue.ToString().Substring(6, 2);

                    return string.Concat(Dd, "/", Mm, "/", Yyyy);
                }
                return null;
            }
            if (CoFormatoFecha == EnuCommon.FormatoFecha.SoloHora)
            {
                if (XobjValue.ToString().Trim().Length == 6)
                {
                    Hh = XobjValue.ToString().Substring(0, 2);
                    Mi = XobjValue.ToString().Substring(2, 2);
                    Ss = XobjValue.ToString().Substring(4, 2);

                }
                else
                {
                    Hh = XobjValue.ToString().Substring(8, 2);
                    Mi = XobjValue.ToString().Substring(10, 2);
                    Ss = XobjValue.ToString().Substring(12, 2);
                }

                string[] a = GetHoraYMeridiano(Hh);

                return string.Concat(a[0], ":", Mi, " ", a[1]);

            }
            if (CoFormatoFecha == EnuCommon.FormatoFecha.FechaYHora)
            {
                Yyyy = XobjValue.ToString().Substring(0, 4);
                Mm = XobjValue.ToString().Substring(4, 2);
                Dd = XobjValue.ToString().Substring(6, 2);

                Hh = XobjValue.ToString().Substring(8, 2);
                Mi = XobjValue.ToString().Substring(10, 2);
                Ss = XobjValue.ToString().Substring(12, 2);

                string[] a = GetHoraYMeridiano(Hh);

                return string.Concat(Dd, "/", Mm, "/", Yyyy, " ", a[0], ":", Mi, " ", a[1]);
            }
            if (CoFormatoFecha == EnuCommon.FormatoFecha.FechaNombre)
            {
                Yyyy = XobjValue.ToString().Substring(0, 4);
                Mm = XobjValue.ToString().Substring(4, 2);
                Dd = XobjValue.ToString().Substring(6, 2);

                DateTime DateValue = new(Yyyy.Num() ?? 0, Mm.Num() ?? 0, Dd.Num() ?? 0);
                DdNombre = DateValue.ToString("dddd", new CultureInfo("es-ES"));
                //DdNombre = DdNombre.PriLetraMayuscula();
                MmNombre = MesCol[(Mm.Num() ?? 0) - 1];

                return string.Concat(DdNombre, " ", Dd, " de ", MmNombre, " del ", Yyyy);

            }
            if (CoFormatoFecha == EnuCommon.FormatoFecha.FechaYHoraNombre)
            {
                Yyyy = XobjValue.ToString().Substring(0, 4);
                Mm = XobjValue.ToString().Substring(4, 2);
                Dd = XobjValue.ToString().Substring(6, 2);

                Hh = XobjValue.ToString().Substring(8, 2);
                Mi = XobjValue.ToString().Substring(10, 2);
                Ss = XobjValue.ToString().Substring(12, 2);

                string[] a = GetHoraYMeridiano(Hh);

                DateTime DateValue = new(Yyyy.Num() ?? 0, Mm.Num() ?? 0, Dd.Num() ?? 0);
                DdNombre = DateValue.ToString("dddd", new CultureInfo("es-ES"));
                //DdNombre = DdNombre.PriLetraMayuscula();
                MmNombre = MesCol[(Mm.Num() ?? 0) - 1];

                return string.Concat(DdNombre, " ", Dd, " de ", MmNombre, " del ", Yyyy, " ", a[0], ":", Mi, " ", a[1]);

            }
            if (CoFormatoFecha == EnuCommon.FormatoFecha.MesAnio)
            {
                Yyyy = XobjValue.ToString().Substring(0, 4);
                Mm = XobjValue.ToString().Substring(4, 2);
                //Dd = XobjValue.ToString().Substring(6, 2);


                //DateTime DateValue = new(Yyyy.Num(), Mm.Num(), Dd.Num());
                //DdNombre = DateValue.ToString("dddd", new CultureInfo("es-ES"));
                //DdNombre = DdNombre.PriLetraMayuscula();
                MmNombre = MesCol[(Mm.Num() ?? 0) - 1];

                return string.Concat(MmNombre, " del ", Yyyy);

            }
            if (CoFormatoFecha == EnuCommon.FormatoFecha.MesNombre)
            {
                Mm = XobjValue.ToString().Substring(4, 2);
                MmNombre = MesCol[(Mm.Num() ?? 0) - 1];
                return MmNombre;

            }
            if (CoFormatoFecha == EnuCommon.FormatoFecha.DiaNombre)
            {
                Yyyy = XobjValue.ToString().Substring(0, 4);
                Mm = XobjValue.ToString().Substring(4, 2);
                Dd = XobjValue.ToString().Substring(6, 2);

                DateTime DateValue = new(Yyyy.Num() ?? 0, Mm.Num() ?? 0, Dd.Num() ?? 0);
                DdNombre = DateValue.ToString("dddd", new CultureInfo("es-ES"));

                return DdNombre;
            }
            if (CoFormatoFecha == EnuCommon.FormatoFecha.DiaNumero)
            {
                //Yyyy = XobjValue.ToString().Substring(0, 4);
                //Mm = XobjValue.ToString().Substring(4, 2);
                Dd = XobjValue.ToString().Substring(6, 2);

                //DateTime DateValue = new DateTime(Yyyy.Num(), Mm.Num(), Dd.Num());
                //DdNombre = DateValue.ToString("dddd", new CultureInfo("es-ES"));

                return Dd;
            }
            return null;

        }


    }


}