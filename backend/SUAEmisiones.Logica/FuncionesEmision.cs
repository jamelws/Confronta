using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using SUAEmisiones.Entidades.Emisiones;
using System;
using System.Collections.Generic;
using System.Globalization;

namespace SUAEmisiones.Logica
{
   

    public class FuncionesEmision : Utilerias
    {


        public List<Emision> ProcesarDirectorioEmisiones(string ruta, IProgress<string>? progress = null)
        {
            progress?.Report("Leyendo archivos...");
            var lst = new List<Emision>();
            if (string.IsNullOrWhiteSpace(ruta) || !Directory.Exists(ruta)) return lst;

            var dir = new DirectoryInfo(ruta);

            foreach (var d in dir.EnumerateDirectories())
                lst.AddRange(ProcesarDirectorioEmisiones(d.FullName, progress));

            foreach (var fi in dir.EnumerateFiles("*.xls"))
            {
                progress?.Report("Archivo " + fi.Name);
                lst.Add(ProcesarArchivoEmision(fi.FullName));
            }
            return lst;
        }

        public Emision ProcesarArchivoEmision(string rutaXls)
        {
            var emi = NuevaEmision();

            if (string.IsNullOrWhiteSpace(rutaXls) || !File.Exists(rutaXls))
                return emi;

            string tmpXlsx = null;

            try
            {
                var ext = Path.GetExtension(rutaXls).ToLowerInvariant();
                if (ext != ".xls") return emi;

                tmpXlsx = Utilidades.Excel03to07(rutaXls); // convierte a xlsx temporal
                if (string.IsNullOrWhiteSpace(tmpXlsx) || !File.Exists(tmpXlsx)) return emi;

                return CargaDatosDesdeXlsx(tmpXlsx, rutaXls);
            }
            catch
            {
                return emi;
            }
            finally
            {
                try { if (!string.IsNullOrWhiteSpace(tmpXlsx) && File.Exists(tmpXlsx)) File.Delete(tmpXlsx); } catch { }
            }
        }

        // ============================
        // CORE PARSER (XLSX)
        // ============================
        private Emision CargaDatosDesdeXlsx(string filenameXlsx, string archivoOrigenXls)
        {
            var emi = NuevaEmision();

            using (var doc = SpreadsheetDocument.Open(filenameXlsx, false))
            {
                var wb = doc.WorkbookPart;
                var sheets = wb.Workbook.Sheets.Elements<Sheet>().ToList();

                // 1) Carátula (si existe)
                foreach (var sh in sheets)
                {
                    var n = (sh.Name?.Value ?? "").Trim();
                    if (EsNombreCaratula(n))
                    {
                        var sd = GetSheetData(wb, sh);
                        if (sd != null)
                        {
                            var car = ParseCaratula(doc, sd);
                            if (car != null)
                                emi.Caratulas.Add(car);
                        }
                        break;
                    }
                }

                // 2) Mensual / Bimestral
                foreach (var sh in sheets)
                {
                    var sheetName = (sh.Name?.Value ?? "").Trim();
                    var sd = GetSheetData(wb, sh);
                    if (sd == null) continue;
                    string[] datos = sheetName.Split(" ".ToCharArray());
                    int Ejercicio = 0;
                    string smes = "";
                    if (datos.Count() == 4)
                    {
                        Ejercicio = int.Parse(datos[3]);
                        smes = datos[2];
                    }
                    if (datos.Count() == 3)
                    {
                        Ejercicio = int.Parse(datos[2]);
                        smes = datos[1];
                    }

                    int mes = ObtenerNumeroMes(smes);

                    if (EsHojaMensual(sheetName))
                    {
                        ParseMensual(doc, sd, sheetName, archivoOrigenXls, emi, Ejercicio, mes);
                        continue;
                    }

                    if (EsHojaBimestral(sheetName))
                    {
                        int bim = 0;
                        switch (mes)
                        {
                            case 1:
                            case 2:
                                bim = 1;
                                break;

                            case 3:
                            case 4:
                                bim = 2;
                                break;

                            case 5:
                            case 6:
                                bim = 3;
                                break;

                            case 7:
                            case 8:
                                bim = 4;
                                break;

                            case 9:
                            case 10:
                                bim = 5;
                                break;

                            case 11:
                            case 12:
                                bim = 6;
                                break;
                        }
                        ParseBimestral(doc, sd, sheetName, archivoOrigenXls, emi, Ejercicio, bim);
                        continue;
                    }
                }
            }

            return emi;
        }
        public static int ObtenerNumeroMes(string nombreMes)
        {
            try
            {
                // Se define la cultura (Español) para asegurar que reconozca los nombres
                CultureInfo culturaEsp = new CultureInfo("es-ES");

                // "MMMM" indica el nombre completo del mes
                DateTime fecha = DateTime.ParseExact(nombreMes, "MMMM", culturaEsp);

                return fecha.Month; // Devuelve de 1 a 12
            }
            catch (FormatException)
            {
                // Manejo de error si el texto no corresponde a un mes
                throw new ArgumentException("El nombre del mes no es válido o no está en español.");
            }
        }
        private static Emision NuevaEmision()
        {
            var e = new Emision();
            e.Caratulas = new List<Caratula>();
            e.Mensuales = new List<Mensual>();
            e.Bimestrales = new List<Bimestral>();
            e.Errores = new List<Entidades.Emisiones.Error>();
            return e;
        }

        private static SheetData GetSheetData(WorkbookPart wb, Sheet sh)
        {
            try
            {
                var wsPart = (WorksheetPart)wb.GetPartById(sh.Id.Value);
                return wsPart?.Worksheet?.GetFirstChild<SheetData>();
            }
            catch { return null; }
        }

        // ============================
        // SHEET NAME DETECTION
        // ============================
        private static bool EsNombreCaratula(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            return name.Equals("Caratula", StringComparison.OrdinalIgnoreCase)
                || name.Equals("Carátula", StringComparison.OrdinalIgnoreCase)
                || name.IndexOf("Caratula", StringComparison.OrdinalIgnoreCase) >= 0
                || name.IndexOf("Carátula", StringComparison.OrdinalIgnoreCase) >= 0
                || name.StartsWith("Emisión", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("Emision", StringComparison.OrdinalIgnoreCase);
        }

        private static bool EsHojaMensual(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            return name.IndexOf("Movimientos EMA", StringComparison.OrdinalIgnoreCase) >= 0
                || name.IndexOf("EMA", StringComparison.OrdinalIgnoreCase) >= 0 && name.IndexOf("Movimientos", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool EsHojaBimestral(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            return name.IndexOf("Movimientos EBA", StringComparison.OrdinalIgnoreCase) >= 0
                || name.IndexOf("EBA", StringComparison.OrdinalIgnoreCase) >= 0 && name.IndexOf("Movimientos", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        // ============================
        // CARATULA PARSER
        // ============================
        private Caratula ParseCaratula(SpreadsheetDocument doc, SheetData sd)
        {
            var car = new Caratula();

            // Nombre: "primer campo sin etiqueta" -> normalmente A1
            car.Nombre = GetValue(doc, sd, "A4");

            // A partir de fila 8:
            // Etiquetas: A y D
            // Valores:   B y E
            for (uint r = 8; r <= 200; r++)
            {
                var labelA = NormalizeLabel(GetValue(doc, sd, $"A{r}"));
                var valueB = GetValue(doc, sd, $"B{r}");

                if (!string.IsNullOrWhiteSpace(labelA))
                    SetCaratulaCampo(car, labelA, valueB);

                var labelD = NormalizeLabel(GetValue(doc, sd, $"D{r}"));
                var valueE = GetValue(doc, sd, $"E{r}");

                if (!string.IsNullOrWhiteSpace(labelD))
                    SetCaratulaCampo(car, labelD, valueE);
            }

            return car;
        }

        private void SetCaratulaCampo(Caratula car, string labelNorm, string rawValue)
        {
            // normalizaciones básicas de valores
            var v = (rawValue ?? "").Trim();

            // Periodo Mensual: "1/2026" o "01/2026" o similar
            if (labelNorm == "PERIODO MENSUAL")
            {
                // intenta formato "M/YYYY"
                var parts = v.Split(new[] { '/', '-', ' ' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length >= 2)
                {
                    if (int.TryParse(parts[0], out int mes) && mes >= 1 && mes <= 12)
                        car.Periodo = new Entidades.Emisiones.Mes(mes);

                    if (int.TryParse(parts[1], out int y))
                        car.Ejercicio = y;
                }
                return;
            }

            switch (labelNorm)
            {
                case "REGISTRO PATRONAL":
                    car.RegistroPatronal = v; return;

                case "NUMERO DE PROPUESTA IMSS":
                case "NÚMERO DE PROPUESTA IMSS":
                    car.NumeroPropuestaIMSS = v; return;

                case "DIAS":
                case "DÍAS":
                    car.Dias = ToInt(v); return;

                case "TOTAL COTIZANTES IMSS":
                    car.TotalCotizantesIMSS = ToInt(v); return;

                case "PRIMA DE RIESGOS DE TRABAJO":
                    car.PrimaRiesgosTrabajo = ToDecimal(v); return;

                case "TIPO DE DOCUMENTO":
                    // puede aparecer 2 veces (IMSS y RCV)
                    var td = ToInt(v);
                    if (car.TipoDocumento == 0) car.TipoDocumento = td;
                    else car.TipoDocumentoRCV = td;
                    return;

                case "CUOTA FIJA":
                    car.CuotaFija = ToDouble(v); return;

                case "EXCEDENTE PATRONAL":
                    car.ExcedentePatronal = ToDouble(v); return;

                case "EXCEDENTE OBRERO":
                    car.ExcedenteObrero = ToDouble(v); return;

                case "PRESTACIONES EN DINERO PATRONAL":
                    car.PrestacionesDineroPatronal = ToDouble(v); return;

                case "PRESTACIONES EN DINERO OBRERO":
                    car.PrestacionesDineroObrero = ToDouble(v); return;

                case "GASTOS MEDICOS Y PENSIONADOS PATRONAL":
                case "GASTOS MÉDICOS Y PENSIONADOS PATRONAL":
                    car.GastosMédicosPensionadosPatronal = ToDouble(v); return;

                case "GASTOS MEDICOS Y PENSIONADOS OBRERO":
                case "GASTOS MÉDICOS Y PENSIONADOS OBRERO":
                    car.GastosMédicosPensionadosObrero = ToDouble(v); return;

                case "RIESGOS DE TRABAJO":
                    car.RiesgosTrabajo = ToDouble(v); return;

                case "INVALIDEZ Y VIDA PATRONAL":
                    car.InvalidezVidaPatronal = ToDouble(v); return;

                case "INVALIDEZ Y VIDA OBRERO":
                    car.InvalidezVidaObrero = ToDouble(v); return;

                case "GUARDERIAS Y PRESTACIONES SOCIALES":
                case "GUARDERÍAS Y PRESTACIONES SOCIALES":
                    car.GuarderíasPrestacionesSociales = ToDouble(v); return;

                case "TOTAL":
                    // puede aparecer en IMSS y también en RCV; si ya hay total y viene otro, conserva el mayor
                    if (car.Total == 0)
                    {
                        var t = ToDouble(v);
                        if (car.Total == 0) car.Total = t;
                        else if (t > car.Total) car.Total = t;
                    }
                    else
                    {
                        var t = ToDouble(v);
                        if (car.TotalRCV == 0) car.TotalRCV = t;
                        else if (t > car.TotalRCV) car.TotalRCV = t;
                    }

                    return;

                // RCV
                case "NUMERO DE PROPUESTA RCV":
                case "NÚMERO DE PROPUESTA RCV":
                    car.NumeroPropuestaRCV = v; return;

                case "TOTAL COTIZANTES RCV":
                    car.TotalCotizantesRCV = ToInt(v); return;

                case "NUMERO DE ACREDITADOS":
                case "NÚMERO DE ACREDITADOS":
                    // en tu código anterior lo guardabas mal; aquí lo dejamos en su campo si existe.
                    // si tu entidad no tiene, lo ignoramos.
                    TrySetProperty(car, "NumeroAcreditados", ToInt(v));
                    return;

                case "TOTAL APORTACION PAT. INFONAVIT":
                case "TOTAL APORTACIÓN PAT. INFONAVIT":
                    car.TotalAportacionPatInfonavit = ToDouble(v); return;

                case "APORTACION PAT. S/C INFONAVIT":
                case "APORTACIÓN PAT. S/C INFONAVIT":
                    car.AportacionPatSCInfonavit = ToDouble(v); return;

                case "APORTACION PAT. C/C INFONAVIT":
                case "APORTACIÓN PAT. C/C INFONAVIT":
                    car.AportacionPatCCInfonavit = ToDouble(v); return;

                case "AMORTIZACION":
                case "AMORTIZACIÓN":
                    car.Amortizacion = ToDouble(v); return;

                case "APORT. PAT. C/C DET. INFONAVIT MAS AMORT.":
                case "APORT.PAT.C / C DET.INFONAVIT MAS AMORT.":
                case "APORT. PAT. C/C DET. INFONAVIT MAS AMORT":
                    car.AportPatCCDetInfonavitAmort = ToDouble(v); return;

                case "SUMA INFONAVIT":
                    car.SumaInfonavit = ToDouble(v); return;

                case "RETIRO":
                    car.RetiroRCV = ToDouble(v); return;

                case "CESANTIA Y VEJEZ PATRONAL":
                case "CESANTÍA Y VEJEZ PATRONAL":
                    car.CesantiaVejezPatronal = ToDouble(v); return;

                case "CESANTIA Y VEJEZ OBRERO":
                case "CESANTÍA Y VEJEZ OBRERO":
                    car.CesantiaVejezObrero = ToDouble(v); return;

                case "SUMA RCV":
                    car.SumaRCV = ToDouble(v); return;

                default:
                    return;
            }
        }

        private static void TrySetProperty(object obj, string propName, object value)
        {
            try
            {
                var pi = obj.GetType().GetProperty(propName);
                if (pi == null || !pi.CanWrite) return;
                pi.SetValue(obj, value);
            }
            catch { }
        }

        // ============================
        // MENSUAL PARSER (EMA)
        // ============================
        private void ParseMensual(SpreadsheetDocument doc, SheetData sd, string sheetName, string archivo, Emision emi, int Ejercicio, int mes)
        {
            var rows = sd.Elements<Row>().ToList();
            if (rows.Count == 0) return;

            int headerRowIndex = FindHeaderRow(doc, rows, new[] { "NSS", "NOMBRE", "ORIGEN DEL MOVIMIENTO" });
            if (headerRowIndex < 0) return;

            var colMap = BuildHeaderMap(doc, rows[headerRowIndex]);

            for (int i = headerRowIndex + 1; i < rows.Count; i++)
            {
                var r = rows[i];
                var ms = new Mensual();
                ms.Archivo = archivo;
                ms.Ejercicio = Ejercicio;
                ms.Mes = new Mes(mes);
                // NSS obligatorio; si no hay, salta fila
                ms.NSS = GetByHeader(doc, r, colMap, "NSS");
                if (string.IsNullOrWhiteSpace(ms.NSS)) continue;

                ms.Nombre = GetByHeader(doc, r, colMap, "NOMBRE");

                ms.OrigendelMovimiento = GetByHeader(doc, r, colMap, "Origen del Movimiento");
                string tm = GetByHeader(doc, r, colMap, "Tipo del Movimiento");
                if(tm.Length ==1)
                {
                    tm = "0" + tm;
                }
                ms.TipodelMovimiento = tm;

                string fech = GetByHeader(doc, r, colMap, "FECHA DEL MOVIMIENTO");
                ms.FechadelMovimiento = ToDate(fech);

                ms.Días = ToInt(GetByHeader(doc, r, colMap, "DÍAS"));
                if (ms.Días == 0) ms.Días = ToInt(GetByHeader(doc, r, colMap, "DIAS"));

                ms.SalarioDiario = ToDouble(GetByHeader(doc, r, colMap, "SALARIO DIARIO"));
                ms.CuotaFija = ToDouble(GetByHeader(doc, r, colMap, "CUOTA FIJA"));

                ms.ExcedentePatronal = ToDouble(GetByHeader(doc, r, colMap, "EXCEDENTE PATRONAL"));
                ms.ExcedenteObrero = ToDouble(GetByHeader(doc, r, colMap, "EXCEDENTE OBRERO"));

                ms.PrestacionesenDineroPatronal = ToDouble(GetByHeader(doc, r, colMap, "PRESTACIONES EN DINERO PATRONAL"));
                ms.PrestacionesenDineroObrero = ToDouble(GetByHeader(doc, r, colMap, "PRESTACIONES EN DINERO OBRERO"));

                ms.GastosMédicosyPensionadosPatronal = ToDouble(GetByHeader(doc, r, colMap, "GASTOS MÉDICOS Y PENSIONADOS PATRONAL"));
                if (ms.GastosMédicosyPensionadosPatronal == 0)
                    ms.GastosMédicosyPensionadosPatronal = ToDouble(GetByHeader(doc, r, colMap, "GASTOS MEDICOS Y PENSIONADOS PATRONAL"));

                ms.GastosMédicosyPensionadosObrero = ToDouble(GetByHeader(doc, r, colMap, "GASTOS MÉDICOS Y PENSIONADOS OBRERO"));
                if (ms.GastosMédicosyPensionadosObrero == 0)
                    ms.GastosMédicosyPensionadosObrero = ToDouble(GetByHeader(doc, r, colMap, "GASTOS MEDICOS Y PENSIONADOS OBRERO"));

                ms.RiesgosdeTrabajo = ToDouble(GetByHeader(doc, r, colMap, "RIESGOS DE TRABAJO"));

                ms.InvalidezyVidaPatronal = ToDouble(GetByHeader(doc, r, colMap, "INVALIDEZ Y VIDA PATRONAL"));
                ms.InvalidezyVidaObrero = ToDouble(GetByHeader(doc, r, colMap, "INVALIDEZ Y VIDA OBRERO"));

                ms.GuarderíasyPrestacionesSociales = ToDouble(GetByHeader(doc, r, colMap, "GUARDERÍAS Y PRESTACIONES SOCIALES"));
                if (ms.GuarderíasyPrestacionesSociales == 0)
                    ms.GuarderíasyPrestacionesSociales = ToDouble(GetByHeader(doc, r, colMap, "GUARDERIAS Y PRESTACIONES SOCIALES"));

                ms.Total = ToDouble(GetByHeader(doc, r, colMap, "TOTAL"));

                emi.Mensuales.Add(ms);
            }
        }

        // ============================
        // BIMESTRAL PARSER (EBA) - según tu definición (10 columnas)
        // ============================
        private void ParseBimestral(SpreadsheetDocument doc, SheetData sd, string sheetName, string archivo, Emision emi, int Ejercicio, int bim)
        {
            var rows = sd.Elements<Row>().ToList();
            if (rows.Count == 0) return;

            int headerRowIndex = FindHeaderRow(doc, rows, new[] { "NSS", "NOMBRE", "FECHA DEL MOVIMIENTO" });
            if (headerRowIndex < 0) return;

            var colMap = BuildHeaderMap(doc, rows[headerRowIndex]);

            for (int i = headerRowIndex + 1; i < rows.Count; i++)
            {
                var r = rows[i];
                var bs = new Bimestral();
                bs.Archivo = archivo;
                bs.Ejercicio = Ejercicio;
                bs.Bimestre = bim;
                bs.NSS = GetByHeader(doc, r, colMap, "NSS");
                if (string.IsNullOrWhiteSpace(bs.NSS)) continue;

                bs.Nombre = GetByHeader(doc, r, colMap, "NOMBRE");
                bs.OrigendelMovimiento = GetByHeader(doc, r, colMap, "Origen del Movimiento");
                string tm = GetByHeader(doc, r, colMap, "Tipo del Movimiento");
                if (tm.Length == 1)
                {
                    tm = "0" + tm;
                }
                bs.TipodelMovimiento = tm;
                string sdat = GetByHeader(doc, r, colMap, "FECHA DEL MOVIMIENTO");
                bs.FechadelMovimiento = ToDate(sdat);

                bs.Días = ToInt(GetByHeader(doc, r, colMap, "DÍAS"));
                if (bs.Días == 0) bs.Días = ToInt(GetByHeader(doc, r, colMap, "DIAS"));

                bs.SalarioDiario = ToDouble(GetByHeader(doc, r, colMap, "SALARIO DIARIO"));
                bs.Retiro = ToDouble(GetByHeader(doc, r, colMap, "RETIRO"));
                bs.CesantíaenEdadAvanzadayVejezPatronal = ToDouble(GetByHeader(doc, r, colMap, "CESANTÍA EN EDAD AVANZADA Y VEJEZ PATRONAL"));
                bs.CesantíaenEdadAvanzadayVejezObrero = ToDouble(GetByHeader(doc, r, colMap, "CESANTÍA EN EDAD AVANZADA Y VEJEZ OBRERO"));
                bs.SubtotalRCV = ToDouble(GetByHeader(doc, r, colMap, "SUBTOTAL RCV"));
                bs.AportaciónPatronal = ToDouble(GetByHeader(doc, r, colMap, "APORTACIÓN PATRONAL"));
                bs.TipodeDescuento = GetByHeader(doc, r, colMap, "Tipo de Descuento");
                bs.ValordeDescuento = ToDouble(GetByHeader(doc, r, colMap, "Valor de Descuento"));

                bs.NúmerodeCrédito = GetByHeader(doc, r, colMap, "Número de Crédito");

                bs.Amortización = ToDouble(GetByHeader(doc, r, colMap, "Amortización"));

                bs.SubtotalInfonavit = ToDouble(GetByHeader(doc, r, colMap, "Subtotal Infonavit"));
                bs.Total = ToDouble(GetByHeader(doc, r, colMap, "Total"));

                emi.Bimestrales.Add(bs);
            }
        }

        // ============================
        // HEADER HELPERS
        // ============================
        private int FindHeaderRow(SpreadsheetDocument doc, List<Row> rows, string[] mustContain)
        {
            for (int i = 0; i < Math.Min(rows.Count, 50); i++)
            {
                var row = rows[i];
                var text = string.Join(" | ", row.Elements<Cell>().Select(c => NormalizeLabel(GetCellValue(doc, c))));
                bool ok = true;
                foreach (var m in mustContain)
                {
                    if (!text.Contains(NormalizeLabel(m))) { ok = false; break; }
                }
                if (ok) return i;
            }
            return -1;
        }

        private Dictionary<string, int> BuildHeaderMap(SpreadsheetDocument doc, Row headerRow)
        {
            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            foreach (var cell in headerRow.Elements<Cell>())
            {
                var cellRef = cell.CellReference?.Value ?? "";
                var colName = string.IsNullOrWhiteSpace(cellRef) ? "" : GetColumnName(cellRef);
                if (string.IsNullOrWhiteSpace(colName)) continue;

                var h = NormalizeLabel(GetCellValue(doc, cell));
                if (string.IsNullOrWhiteSpace(h)) continue;

                int col = ColumnNameToNumber(colName);
                if (!map.ContainsKey(h))
                    map.Add(h, col);
            }

            return map;
        }

        private string GetByHeader(SpreadsheetDocument doc, Row row, Dictionary<string, int> map, string header)
        {
            var h = NormalizeLabel(header);
            if (!map.TryGetValue(h, out int col)) return "";

            // construir referencia: buscar celda con esa columna
            // en openxml las celdas pueden venir dispersas; buscamos por CellReference
            foreach (var cell in row.Elements<Cell>())
            {
                var cellRef = cell.CellReference?.Value ?? "";
                var colName = string.IsNullOrWhiteSpace(cellRef) ? "" : GetColumnName(cellRef);
                if (string.IsNullOrWhiteSpace(colName)) continue;

                int c = ColumnNameToNumber(colName);
                if (c == col)
                    return (GetCellValue(doc, cell) ?? "").Trim();
            }

            return "";
        }

        // ============================
        // CELL HELPERS (A1 access)
        // ============================
        private string GetValue(SpreadsheetDocument doc, SheetData sd, string cellRef)
        {
            if (sd == null || string.IsNullOrWhiteSpace(cellRef)) return "";
            var (colName, rowIndex) = SplitCellRef(cellRef);
            if (rowIndex == 0 || string.IsNullOrWhiteSpace(colName)) return "";

            var row = sd.Elements<Row>().FirstOrDefault(r => (uint)(r.RowIndex?.Value ?? 0) == rowIndex);
            if (row == null) return "";

            foreach (var cell in row.Elements<Cell>())
            {
                var cr = cell.CellReference?.Value ?? "";
                if (cr.Equals(cellRef, StringComparison.OrdinalIgnoreCase))
                    return (GetCellValue(doc, cell) ?? "").Trim();
            }

            return "";
        }

        private static (string col, uint row) SplitCellRef(string cellRef)
        {
            string col = new string(cellRef.Where(char.IsLetter).ToArray()).ToUpperInvariant();
            string rowStr = new string(cellRef.Where(char.IsDigit).ToArray());
            if (!uint.TryParse(rowStr, out uint row)) row = 0;
            return (col, row);
        }

        private static string NormalizeLabel(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            var t = s.Trim().ToUpperInvariant();
            t = t.Replace("Á", "A").Replace("É", "E").Replace("Í", "I").Replace("Ó", "O").Replace("Ú", "U").Replace("Ü", "U");
            t = t.Replace("Ñ", "N");
            t = t.Replace("\n", " ").Replace("\r", " ").Replace("\t", " ");
            while (t.Contains("  ")) t = t.Replace("  ", " ");
            return t.Trim();
        }

        private static int ColumnNameToNumber(string col)
        {
            int sum = 0;
            for (int i = 0; i < col.Length; i++)
            {
                sum *= 26;
                sum += (col[i] - 'A' + 1);
            }
            return sum;
        }

        // ============================
        // SAFE PARSERS
        // ============================
        private static string CleanNumeric(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "0";
            var t = s.Trim();

            if (t == "-" || t.Equals("N/A", StringComparison.OrdinalIgnoreCase)) return "0";

            // quita $ y comas
            t = t.Replace("$", "").Replace(",", "").Trim();

            // paréntesis negativos
            if (t.StartsWith("(") && t.EndsWith(")"))
                t = "-" + t.Substring(1, t.Length - 2);

            return t;
        }

        private static int ToInt(string s)
        {
            var t = CleanNumeric(s);
            if (int.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out var i)) return i;
            if (double.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) return (int)Math.Round(d);
            if (int.TryParse(t, NumberStyles.Any, new CultureInfo("es-MX"), out i)) return i;
            return 0;
        }

        private static double ToDouble(string s)
        {
            var t = CleanNumeric(s);
            if (double.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) return d;
            if (double.TryParse(t, NumberStyles.Any, new CultureInfo("es-MX"), out d)) return d;
            return 0d;
        }

        private static decimal ToDecimal(string s)
        {
            var t = CleanNumeric(s);
            if (decimal.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) return d;
            if (decimal.TryParse(t, NumberStyles.Any, new CultureInfo("es-MX"), out d)) return d;
            return 0m;
        }

        private static DateTime? ToDate(string s)
        {
            if (string.IsNullOrWhiteSpace(s) || s == "-")
                return null;

            var t = s.Trim().ToUpperInvariant();

            // Caso 1: OADate (Excel numérico)
            if (double.TryParse(CleanNumeric(t), NumberStyles.Any, CultureInfo.InvariantCulture, out var oa) && oa > 1000)
            {
                try { return DateTime.FromOADate(oa); } catch { }
            }

            // Caso 2: reemplazar meses SUA (ENE, FEB, etc.)
            var meses = new Dictionary<string, string>
            {
                { "ENE", "01" },
                { "FEB", "02" },
                { "MAR", "03" },
                { "ABR", "04" },
                { "MAY", "05" },
                { "JUN", "06" },
                { "JUL", "07" },
                { "AGO", "08" },
                { "SEP", "09" },
                { "OCT", "10" },
                { "NOV", "11" },
                { "DIC", "12" }
            };

            foreach (var kv in meses)
            {
                if (t.Contains("/" + kv.Key + "/"))
                {
                    t = t.Replace("/" + kv.Key + "/", "/" + kv.Value + "/");
                    break;
                }
            }

            // Caso 3: parse final
            if (DateTime.TryParseExact(
                t,
                new[] { "d/M/yyyy", "dd/MM/yyyy" },
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out var dt))
                return dt;

            if (DateTime.TryParse(t, new CultureInfo("es-MX"), DateTimeStyles.None, out dt))
                return dt;

            return DateTime.MinValue;
        }

        private void CrearHojaMensual(XLWorkbook wb, List<Mensual> mensuales)
        {
            var ws = wb.Worksheets.Add("Mensual");

            string[] headers =
            {
          "Ejercicio","Mes","NSS","Nombre","Origen","Tipo","Fecha","Dias","Salario","Cuota","Excedente P","Excedente O",
          "Prest P","Prest O","Gastos P","Gastos O","Riesgos","Inv P","Inv O","Guarderias","Total"
      };

            for (int i = 0; i < headers.Length; i++)
                ws.Cell(1, i + 1).Value = headers[i];

            var headerRange = ws.Range(1, 1, 1, headers.Length);
            EstiloHeader(headerRange);

            ws.Column(1).Width = 15;
            ws.Column(2).Width = 15;
            ws.Column(3).Width = 15;
            ws.Column(4).Width = 41.85;
            ws.Columns(5, 21).Width = 20;

            int r = 2;
            foreach (var m in mensuales)
            {
                SetEnt(ws.Cell(r, 1), m.Ejercicio);
                SetEnt(ws.Cell(r, 2), m.Mes != null ? m.Mes.Numero : 0);
                ws.Cell(r, 3).Value = m.NSS ?? "";
                ws.Cell(r, 4).Value = m.Nombre ?? "";

                ws.Cell(r, 5).Value = m.OrigendelMovimiento ?? "";
                ws.Cell(r, 6).Value = m.TipodelMovimiento ?? "";

                if (m.FechadelMovimiento != null && m.FechadelMovimiento != DateTime.MinValue)
                    ws.Cell(r, 7).Value = m.FechadelMovimiento;

                SetEnt(ws.Cell(r, 8), m.Días);
                SetNum(ws.Cell(r, 9), m.SalarioDiario);
                SetNum(ws.Cell(r, 10), m.CuotaFija);
                SetNum(ws.Cell(r, 11), m.ExcedentePatronal);
                SetNum(ws.Cell(r, 12), m.ExcedenteObrero);

                SetNum(ws.Cell(r, 13), m.PrestacionesenDineroPatronal);
                SetNum(ws.Cell(r, 14), m.PrestacionesenDineroObrero);
                SetNum(ws.Cell(r, 15), m.GastosMédicosyPensionadosPatronal);
                SetNum(ws.Cell(r, 16), m.GastosMédicosyPensionadosObrero);
                SetNum(ws.Cell(r, 17), m.RiesgosdeTrabajo);
                SetNum(ws.Cell(r, 18), m.InvalidezyVidaPatronal);
                SetNum(ws.Cell(r, 19), m.InvalidezyVidaObrero);
                SetNum(ws.Cell(r, 20), m.GuarderíasyPrestacionesSociales);

                SetNum(ws.Cell(r, 21), m.Total);

                r++;
            }

            ws.Column(7).Style.DateFormat.Format = "dd/MM/yyyy";
            ws.Column(8).Style.NumberFormat.Format = "##0";
            ws.Columns(9, 21).Style.NumberFormat.Format = "#,##0.00";

            var used = ws.RangeUsed();
            if (used != null) EstiloTabla(used);

            ws.SheetView.FreezeRows(1);
        }

        private void CrearHojaBimestral(XLWorkbook wb, List<Bimestral> bimestrales)
        {
            var ws = wb.Worksheets.Add("Bimestral");

            string[] headers =
            {
          "Ejercicio","Bimestre","NSS","Nombre","Origen","Tipo","Fecha","Dias","Salario","Retiro",
          "Cesantia P","Cesantia O","Subtotal RCV","Aportacion Patronal",
          "Tipo Descuento","Valor Descuento","Numero Credito","Amortizacion","Subtotal INFONAVIT","Total"
      };

            for (int i = 0; i < headers.Length; i++)
                ws.Cell(1, i + 1).Value = headers[i];

            var headerRange = ws.Range(1, 1, 1, headers.Length);
            EstiloHeader(headerRange);

            ws.Column(1).Width = 15;
            ws.Column(2).Width = 15;
            ws.Column(3).Width = 15;
            ws.Column(4).Width = 53.57;
            ws.Columns(5, 20).Width = 20;

            int r = 2;
            foreach (var b in bimestrales)
            {
                SetEnt(ws.Cell(r, 1), b.Ejercicio);
                SetEnt(ws.Cell(r, 2), b.Bimestre);

                ws.Cell(r, 3).Value = b.NSS ?? "";
                ws.Cell(r, 4).Value = b.Nombre ?? "";

                ws.Cell(r, 5).Value = b.OrigendelMovimiento ?? "";
                ws.Cell(r, 6).Value = b.TipodelMovimiento ?? "";

                if (b.FechadelMovimiento != DateTime.MinValue)
                    ws.Cell(r, 7).Value = b.FechadelMovimiento;

                SetEnt(ws.Cell(r, 8), b.Días);
                SetNum(ws.Cell(r, 9), b.SalarioDiario);
                SetNum(ws.Cell(r, 10), b.Retiro);

                SetNum(ws.Cell(r, 11), b.CesantíaenEdadAvanzadayVejezPatronal);
                SetNum(ws.Cell(r, 12), b.CesantíaenEdadAvanzadayVejezObrero);
                SetNum(ws.Cell(r, 13), b.SubtotalRCV);
                SetNum(ws.Cell(r, 14), b.AportaciónPatronal);

                ws.Cell(r, 15).Value = b.TipodeDescuento ?? "";
                SetNum(ws.Cell(r, 16), b.ValordeDescuento);

                ws.Cell(r, 17).Value = b.NúmerodeCrédito ?? "";
                SetNum(ws.Cell(r, 18), b.Amortización);
                SetNum(ws.Cell(r, 19), b.SubtotalInfonavit);
                SetNum(ws.Cell(r, 20), b.Total);

                r++;
            }

            ws.Column(7).Style.DateFormat.Format = "dd/MM/yyyy";
            ws.Column(8).Style.NumberFormat.Format = "##0";
            ws.Columns(9, 20).Style.NumberFormat.Format = "#,##0.00";

            var used = ws.RangeUsed();
            if (used != null) EstiloTabla(used);

            ws.SheetView.FreezeRows(1);
        }

        private void CrearHojaCaratula(XLWorkbook wb, List<Caratula> caratulas)
        {
            var ws = wb.Worksheets.Add("Caratula");

            string[] headers =
            {
        "Nombre",
        "Ejercicio",
        "Periodo",
        "Registro Patronal",
        "Número Propuesta IMSS",
        "Días",
        "Total Cotizantes IMSS",
        "Prima Riesgos Trabajo",
        "Tipo Documento IMSS",

        "Cuota Fija",
        "Excedente Patronal",
        "Excedente Obrero",
        "Prestaciones Dinero Patronal",
        "Prestaciones Dinero Obrero",
        "Gastos Médicos Pensionados Patronal",
        "Gastos Médicos Pensionados Obrero",
        "Riesgos Trabajo",
        "Invalidez Vida Patronal",
        "Invalidez Vida Obrero",
        "Guarderías Prestaciones Sociales",
        "Total IMSS",

        "Número Propuesta RCV",
        "Total Cotizantes RCV",
        "Tipo Documento RCV",

        "Número Acreditados",
        "Total Aportación Pat. Infonavit",
        "Aportación Pat. SC Infonavit",
        "Aportación Pat. CC Infonavit",
        "Amortización",
        "Aport. Pat. CC Det. Infonavit Amort.",
        "Suma Infonavit",

        "Retiro RCV",
        "Cesantía Vejez Patronal",
        "Cesantía Vejez Obrero",
        "Suma RCV",
        "Total RCV"
    };

            // headers
            for (int i = 0; i < headers.Length; i++)
                ws.Cell(1, i + 1).Value = headers[i];

            EstiloHeader(ws.Range(1, 1, 1, headers.Length));

            // ancho columnas
            ws.Column(1).Width = 45;
            ws.Columns(2, headers.Length).Width = 22;

            int r = 2;

            foreach (var c in caratulas)
            {
                ws.Cell(r, 1).Value = c.Nombre ?? "";
                SetEnt(ws.Cell(r, 2), c.Ejercicio);
                SetNum(ws.Cell(r, 3), c.Periodo.Numero);
                ws.Cell(r, 4).Value = c.RegistroPatronal ?? "";
                ws.Cell(r, 5).Value = c.NumeroPropuestaIMSS ?? "";

                SetEnt(ws.Cell(r, 6), c.Dias);
                SetEnt(ws.Cell(r, 7), c.TotalCotizantesIMSS);
                ws.Cell(r, 8).Value = c.PrimaRiesgosTrabajo.ToString();
                SetEnt(ws.Cell(r, 9), c.TipoDocumento);

                SetNum(ws.Cell(r, 10), c.CuotaFija);
                SetNum(ws.Cell(r, 11), c.ExcedentePatronal);
                SetNum(ws.Cell(r, 12), c.ExcedenteObrero);
                SetNum(ws.Cell(r, 13), c.PrestacionesDineroPatronal);
                SetNum(ws.Cell(r, 14), c.PrestacionesDineroObrero);
                SetNum(ws.Cell(r, 15), c.GastosMédicosPensionadosPatronal);
                SetNum(ws.Cell(r, 16), c.GastosMédicosPensionadosObrero);
                SetNum(ws.Cell(r, 17), c.RiesgosTrabajo);
                SetNum(ws.Cell(r, 18), c.InvalidezVidaPatronal);
                SetNum(ws.Cell(r, 19), c.InvalidezVidaObrero);
                SetNum(ws.Cell(r, 20), c.GuarderíasPrestacionesSociales);
                SetNum(ws.Cell(r, 21), c.Total);

                ws.Cell(r, 22).Value = c.NumeroPropuestaRCV ?? "";
                SetEnt(ws.Cell(r, 23), c.TotalCotizantesRCV);
                SetEnt(ws.Cell(r, 24), c.TipoDocumentoRCV);

                SetNum(ws.Cell(r, 25), c.NumeroAcreditados);
                SetNum(ws.Cell(r, 26), c.TotalAportacionPatInfonavit);
                SetNum(ws.Cell(r, 27), c.AportacionPatSCInfonavit);
                SetNum(ws.Cell(r, 28), c.AportacionPatCCInfonavit);
                SetNum(ws.Cell(r, 29), c.Amortizacion);
                SetNum(ws.Cell(r, 30), c.AportPatCCDetInfonavitAmort);
                SetNum(ws.Cell(r, 31), c.SumaInfonavit);

                SetNum(ws.Cell(r, 32), c.RetiroRCV);
                SetNum(ws.Cell(r, 33), c.CesantiaVejezPatronal);
                SetNum(ws.Cell(r, 34), c.CesantiaVejezObrero);
                SetNum(ws.Cell(r, 35), c.SumaRCV);
                SetNum(ws.Cell(r, 36), c.TotalRCV);

                r++;
            }

            // formatos
            ws.Columns(2, 2).Style.NumberFormat.Format = "##0";
            ws.Columns(6, 7).Style.NumberFormat.Format = "##0";
            ws.Columns(9, 9).Style.NumberFormat.Format = "##0";

            ws.Columns(8, 8).Style.NumberFormat.Format = "#,##0.0000";
            ws.Columns(10, 36).Style.NumberFormat.Format = "#,##0.00";

            var used = ws.RangeUsed();
            if (used != null)
                EstiloTabla(used);

            ws.SheetView.FreezeRows(1);
        }

        public void Exportacion(string filePath, Emision emision)
        {
            using (var wb = new XLWorkbook())
            {
                CrearHojaCaratula(wb, emision.Caratulas);
                CrearHojaBimestral(wb, emision.Bimestrales);
                CrearHojaMensual(wb, emision.Mensuales);

                wb.SaveAs(filePath);
            }
        }


        /// <summary>
        /// Determina campos Enteros
        /// </summary>
        /// <param name="cell"></param>
        /// <param name="value"></param>
        private static void SetEnt(IXLCell cell, int? value)
        {
            if (value == null || value == 0)
            {
                cell.Value = "";
                return;
            }
            cell.Value = value;
        }

        /// <summary>
        /// Determina campos Numéricos (decimales) y les asigna formato; si el valor es 0, deja la celda vacía
        /// </summary>
        /// <param name="cell"></param>
        /// <param name="value"></param>
        private static void SetNum(IXLCell cell, double? value)
        {
            if (value == null || value == 0)
            {
                cell.Value = "";
                return;
            }
            cell.Value = value;
        }

        private static void EstiloHeader(IXLRange headerRange)
        {
            headerRange.Style.Font.Bold = true;
            headerRange.Style.Font.FontName = "Segoe UI";
            headerRange.Style.Font.FontSize = 11;
            headerRange.Style.Font.FontColor = XLColor.White;

            headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F2937");

            headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            headerRange.Style.Alignment.WrapText = true;

            headerRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            headerRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            var row = headerRange.Row(1).WorksheetRow();
            row.Height = 49.5;
        }

        private static void EstiloTabla(IXLRange usedRange)
        {
            usedRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            usedRange.Style.Alignment.WrapText = true;

            usedRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            usedRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        }
    }
}