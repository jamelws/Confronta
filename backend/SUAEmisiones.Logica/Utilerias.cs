using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace SUAEmisiones.Logica
{
    public class Utilerias
    {

        public decimal Decimales(string v)
        {
            string sdec, sent = "";
            sent = v.Substring(0, v.Length - 2);

            sdec = v.Substring(v.Length - 2, 2);
            string salida = sent + "." + sdec;
            return decimal.Parse(salida);
        }
        public static double DblStr(string v)
        {
            if (string.IsNullOrEmpty(v)) return 0;
            return double.Parse(v);
        }
        public static string GetColumnName(string cellReference)
        {
            Regex regex = new Regex("[A-Za-z]+");
            Match match = regex.Match(cellReference);

            return match.Value;
        }

        public static string GetCellValue(SpreadsheetDocument document, Cell cell)
        {

            try
            {
                if ((cell.CellValue == null))
                {
                    return "";
                }

                string value = cell.CellValue.InnerXml.Replace("#N/A", "");

                if (cell.DataType != null && cell.DataType.Value == CellValues.SharedString)
                {
                    SharedStringTablePart stringTablePart = document.WorkbookPart.SharedStringTablePart;
                    var utf8 = Encoding.UTF8;
                    byte[] utfBytes = utf8.GetBytes(stringTablePart.SharedStringTable.ChildElements[Int32.Parse(value)].InnerText);
                    string myString = utf8.GetString(utfBytes, 0, utfBytes.Length);
                    return myString;
                }
                else
                {
                    var utf8 = Encoding.UTF8;
                    byte[] utfBytes = utf8.GetBytes(value);
                    string myString = utf8.GetString(utfBytes, 0, utfBytes.Length);
                    return myString;
                }

            }
            catch (Exception ex)
            {
                return ex.Message.ToString();
            }
        }

    }
}
