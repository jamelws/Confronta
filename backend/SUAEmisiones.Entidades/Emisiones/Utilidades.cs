using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ClosedXML.Excel;
using ExcelDataReader;

namespace SUAEmisiones.Entidades.Emisiones
{
    public static class Utilidades
    {

        //declare a variable to hold the CurrentCulture
        private static System.Globalization.CultureInfo oldCI;
        //get the old CurrenCulture and set the new, en-US
        private static void SetNewCurrentCulture()
        {
            oldCI = System.Threading.Thread.CurrentThread.CurrentCulture;
            System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("es-MX");
        }
        //reset Current Culture back to the originale
        private static void ResetCurrentCulture()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture = oldCI;
        }
        public static string Excel03to07(string fullName)
        {
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

            var xlsxFile = Path.ChangeExtension(fullName, ".xlsx");

            using var stream = File.Open(fullName, FileMode.Open, FileAccess.Read);
            using var reader = ExcelReaderFactory.CreateReader(stream);

            var result = reader.AsDataSet();

            using var workbook = new XLWorkbook();

            foreach (DataTable table in result.Tables)
            {
                var ws = workbook.Worksheets.Add(table.TableName);

                for (int r = 0; r < table.Rows.Count; r++)
                {
                    for (int c = 0; c < table.Columns.Count; c++)
                    {
                        if(table.Rows[r][c] != DBNull.Value)
                            ws.Cell(r + 1, c + 1).Value = table.Rows[r][c].ToString();
                    }
                }
            }

            workbook.SaveAs(xlsxFile);

            return xlsxFile;
        }


    }
}
