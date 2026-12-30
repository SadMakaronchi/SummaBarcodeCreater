using System;
using System.Globalization;
using System.Linq;

namespace SummaAcrobat
{
    // Geometry is expressed in millimetres. The caller supplies its PDF drawing function.
    public static class PdfBarcode
    {
        static readonly string[] Code = { "11000", "00011", "00101", "00110", "01001",
            "01010", "01100", "10001", "10010", "10100" };

        public static string Encode(string number)
        {
            if (string.IsNullOrEmpty(number) || number.Any(c => c < '0' || c > '9'))
                throw new ArgumentException("Ожидается строка цифр.", nameof(number));
            string check = ((10 - number.Sum(c => c - '0') % 10) % 10).ToString(CultureInfo.InvariantCulture);
            return "1" + string.Concat((number + check).Select(c => Code[c - '0'])) + "1";
        }

        public static void Draw(Action<double,double,double,double> rectangle, string number,
            bool reverse, double left, double right, double bottom, double top)
        {
            string bits = Encode(number);
            double span = (bits.Length - 1) * 3.51 + 1.52;
            for (int i = 0; i < bits.Length; i++)
            {
                double height = bits[i] == '1' ? 9.53 : 3.81;
                if (!reverse) rectangle(right - span + i * 3.51, bottom + 3, 1.52, height);
                else rectangle(left + span - i * 3.51 - 1.52, top - 3 - height, 1.52, height);
            }
        }
    }
}