using System.Collections;
using System.Data;
using System.Globalization;

namespace Office.Utility.Global
{
    public static partial class Glo
    {
        public static decimal? Deci(this IDataReader dr, string field) => Deci(dr[field]);
        public static int? Num(this object value)
        {
            if (ReferenceEquals(value, System.DBNull.Value))
            {
                return null;
            }
            if (value == null)
            {
                return null;
            }
            if (value.ToString().Trim().Equals(""))
            {
                return null;
            }
            return Convert.ToInt32(value);
        }
        public static string? NumFormatExcel(this object value, int qtDecimal = 2, bool round = false)
        {
            if (object.ReferenceEquals(value, DBNull.Value))
            {
                return null;
            }
            if (value == null)
            {
                return null;
            }
            if (value.ToString().Trim().Equals(""))
            {
                return null;
            }
            if (round == true)
            {
                value = Math.Round((decimal)value, 1);
            }


            return string.Format("{0:0" + (qtDecimal > 0 ? ".".PadRight(qtDecimal + 1, Convert.ToChar("0")) : "") + "}", value);
        }

        // //decimalVar.ToString("0.00")
        public static string? NumFormat(this object value, int qtDecimal = 2)
        {
            if (object.ReferenceEquals(value, DBNull.Value))
            {
                return null;
            }
            if (value == null)
            {
                return null;
            }
            if (value.ToString().Trim().Equals(""))
            {
                return null;
            }
            return string.Format("{0:#,##0" + (qtDecimal > 0 ? ".".PadRight(qtDecimal + 1, Convert.ToChar("0")) : "") + "}", value);
        }
        public static decimal? Deci(this object value)
        {
            if (object.ReferenceEquals(value, DBNull.Value))
            {
                return null;
            }
            if (value == null)
            {
                return null;
            }
            if (value.ToString().Trim().Equals(""))
            {
                return 0;
            }
            CultureInfo r = new CultureInfo("es-PE");
            r.NumberFormat.CurrencyDecimalSeparator = ".";
            r.NumberFormat.CurrencyGroupSeparator = ".";
            r.NumberFormat.NumberDecimalSeparator = ".";
            r.NumberFormat.PercentDecimalSeparator = ".";
            System.Threading.Thread.CurrentThread.CurrentCulture = r;
            decimal.TryParse(value.ToString(), out decimal val);
            return val;

        }
        public static int? Num(this IDataReader dr, string field) => Numero(dr[field]);

        public static int? Num(this DataRowView dr, string field) => Numero(dr[field]);

        public static int? Num(this DataRow dr, string field) => Numero(dr[field]);

        public static int? Num(this IDictionary dr, string field) => Numero(dr[field]);

        public static int? Num(this string value) => Numero(value);

        private static int? Numero(object value)
        {
            if (value == null) { return 0; }
            if (value.ToString().Trim().Equals("")) { return 0; }
            if (value.GetType().BaseType.FullName == "System.Enum") { return Convert.ToInt32(value); }
            return int.Parse(value.ToString());
        }

        public static bool EsNumero(this object value)
        {
            bool isNumeric = int.TryParse(value.Text(), out int n);
            if (isNumeric) { return true; }
            bool isDecimal = decimal.TryParse(value.Text(), out decimal d);
            return isDecimal;
        }



    }

}
