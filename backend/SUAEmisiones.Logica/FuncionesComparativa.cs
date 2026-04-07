using ClosedXML.Excel;
using SUAEmisiones.Entidades.Comparativa;
using SUAEmisiones.Entidades.Emisiones;
using SUAEmisiones.Entidades.SUA;
using System;
using System.Collections.Generic;
using System.Text;

namespace SUAEmisiones.Logica
{
    public static class FuncionesComparativa
    {
        public static Entidades.Comparativa.Comparativo ObtenerComparativo(int Ejercicio, int mes, SUA sua, Emision emi, List<Comparativo> listado)
        {
            var resultado = new Entidades.Comparativa.Comparativo();
            resultado.Generales = ObtenerGenerales(sua, emi, mes, Ejercicio, listado);
            resultado.Trabajadores = ObtenerTrabajadores(Ejercicio, mes, sua, emi);
            resultado.Movimientos = ObtenerMovimientos(Ejercicio, mes, sua, emi);
            return resultado;
        }

        private static List<Entidades.Comparativa.General> ObtenerGenerales(SUA sua, Emision emi, int mes, int ejercicio,List<Comparativo> listado)
        {
            var resultado = new List<Entidades.Comparativa.General>();

            string periodoBuscado = mes.ToString("00") + ejercicio.ToString();

            var patronalSUA = sua.Patronales
                .Where(p => p.Mes == periodoBuscado)
                .ToList();

            var caratulaEMA = emi.Caratulas
                .Where(c => c.Periodo.Numero == mes && c.Ejercicio == ejercicio)
                .ToList();

            var todosRegistros = patronalSUA
                .Select(p => p.RegistroPatronal)
                .Union(caratulaEMA.Select(c => c.RegistroPatronal))
                .Distinct()
                .ToList();

            foreach (var rp in todosRegistros)
            {
                var p = patronalSUA.FirstOrDefault(x => x.RegistroPatronal == rp);
                var c = caratulaEMA.FirstOrDefault(x => x.RegistroPatronal == rp);
                decimal Rps = 0m;

                if (!string.IsNullOrWhiteSpace(p?.PrimaRiesgos) && p.PrimaRiesgos.Length >= 7)
                {
                    string valor = p.PrimaRiesgos.Trim();

                    string parteEntera = valor.Substring(0, 2);
                    string parteDecimal = valor.Substring(valor.Length - 5, 5);

                    string numeroFormado = $"{parteEntera}.{parteDecimal}";

                    decimal.TryParse(numeroFormado,
                                     System.Globalization.NumberStyles.Any,
                                     System.Globalization.CultureInfo.InvariantCulture,
                                     out Rps);
                }
                
                General gral = new Entidades.Comparativa.General
                {
                    Ejercicio = ejercicio,
                    Mes = mes,

                    RPSUA = p?.RegistroPatronal,
                    RPEMA = c?.RegistroPatronal,
                    ResultadoRP = ObtenerResultadoS(p != null, c != null,
                                                   p?.RegistroPatronal,
                                                   c?.RegistroPatronal),

                    DiasCotSUA = p?.DiasCotizados ?? 0,
                    DiasCotEMA = Dias(mes, listado, c?.Dias),
                    
                    NoTrabSUA = p?.NumeroTrabajadores ?? 0,
                    NoTrabEMA = c?.NumeroAcreditados ?? 0,
                    ResultadoNoTrab = ObtenerResultadoS(p != null, c != null,
                                                       p?.NumeroTrabajadores,
                                                       c?.NumeroAcreditados),

                    PRTSUA = Rps,
                    PRTEMA = c?.PrimaRiesgosTrabajo ?? 0
                };
                double sal = 0;
                gral.ResultadoPRT = ObtenerResultado(p != null, c != null,
                                                    gral.PRTEMA,
                                                    gral.PRTSUA, ref sal);
                gral.ResultadoDias = ObtenerResultadoS(p != null, c != null,
                                                     gral.DiasCotEMA,
                                                     gral.DiasCotSUA);

                gral.PRTDIF = sal;
                resultado.Add(gral);
            }

            return resultado;
        }

        private static int Dias(int mes, List<Comparativo> listado, int? dias)
        {
            switch(mes)
            {
                default:
                    if(dias != null)
                        return dias.Value;
                    else
                        return 0;

                case 2:
                case 4:
                case 6:
                case 8:
                case 10:
                case 12:
                    General mesant = listado.Last().Generales.Last();

                    int diasant = mesant.DiasCotEMA;
                    if(dias != null)
                    {
                        return diasant + dias.Value;
                    }
                    else
                    {
                        return diasant;
                    }
            }
        }

        private static Estado ObtenerResultadoS(bool existeSUA, bool existeEMA, object valorSUA, object valorEMA)
        {
            if (existeSUA && existeEMA)
            {
                if ((valorSUA?.ToString() ?? "") == (valorEMA?.ToString() ?? ""))
                    return Estado.Ok; // OK
                else
                {
                    string strSUA = valorSUA?.ToString() ?? "";
                    string strEMA = valorEMA?.ToString() ?? "";
                    double? dSUA = 0, dEMA = 0;

                    if (existeSUA)
                    {
                        if (Esmonto(strSUA))
                        {
                            dSUA = Convert.ToDouble(strSUA);
                        }
                    }
                    if (existeEMA)
                    {
                        if (Esmonto(strEMA))
                        {
                            dEMA = Convert.ToDouble(strEMA);
                        }
                    }

                    if (dSUA == 0 && dEMA != 0)
                    {
                        return Estado.SoloEMA; // Solo EMA (SUA es 0, EMA no)

                    }
                    else if (dSUA != 0 && dEMA == 0)
                    {
                        return Estado.SoloSUA; // Solo SUA (EMA es 0, SUA no)
                    }

                    else if (dSUA != 0 && dEMA != 0)
                    {
                        if (dSUA != dEMA)
                        {
                            return Estado.Diferencia;
                        }
                        return Estado.SoloSUA; // Solo SUA (EMA es 0, SUA no)
                    }
                    else
                    {
                        if (!Esmonto(strSUA) && !Esmonto(strEMA))
                        {
                            if (existeSUA && !existeEMA)
                                return Estado.SoloSUA; // Solo SUA

                            if (!existeSUA && existeEMA)
                                return Estado.SoloEMA; // Solo EMA

                            if (existeEMA && existeSUA)
                            {
                                if (LimpiarNombre(strSUA) == LimpiarNombre(strSUA))
                                {
                                    return Estado.Ok;
                                }
                                else
                                {
                                    return Estado.Diferencia;
                                }
                            }
                        }
                        else

                            return Estado.Ok; // OK (ambos son 0 o ambos son no 0 pero diferentes)
                    }
                }
            }

            if (existeSUA && !existeEMA)
                return Estado.SoloSUA; // Solo SUA

            if (!existeSUA && existeEMA)
                return Estado.SoloEMA; // Solo EMA

            return 0;
        }
        private static Estado ObtenerResultado(bool existeSUA, bool existeEMA, object valorSUA, object valorEMA, ref double diferencia)
        {
            if (existeSUA && existeEMA)
            {
                if ((valorSUA?.ToString() ?? "") == (valorEMA?.ToString() ?? ""))
                    return Estado.Ok; // OK
                else
                {
                    string strSUA = valorSUA?.ToString() ?? "";
                    string strEMA = valorEMA?.ToString() ?? "";
                    double? dSUA = 0, dEMA = 0;

                    if (existeSUA)
                    {
                        if (Esmonto(strSUA))
                        {
                            dSUA = Convert.ToDouble(strSUA);
                        }
                    }
                    if (existeEMA)
                    {
                        if (Esmonto(strEMA))
                        {
                            dEMA = Convert.ToDouble(strEMA);
                        }
                    }

                    if (dSUA == 0 && dEMA != 0)
                    {
                        return Estado.SoloEMA; // Solo EMA (SUA es 0, EMA no)
                    }
                    else if (dSUA != 0 && dEMA == 0)
                    {
                        return Estado.SoloSUA; // Solo SUA (EMA es 0, SUA no)
                    }
                    else if (dSUA != 0 && dEMA != 0)
                    {
                        if (dSUA != dEMA)
                        {
                            diferencia = dSUA.Value - dEMA.Value;
                            return Estado.Diferencia;
                        }
                        else
                        {
                            return Estado.Ok;
                        }
                    }
                    else
                    {
                        if (!Esmonto(strSUA) && !Esmonto(strEMA))
                        {
                            if (existeSUA && !existeEMA)
                                return Estado.SoloSUA; // Solo SUA

                            if (!existeSUA && existeEMA)
                                return Estado.SoloEMA; // Solo EMA

                            if (existeEMA && existeSUA)
                            {
                                if (LimpiarNombre(strSUA) == LimpiarNombre(strSUA))
                                {
                                    return Estado.Ok;
                                }
                                else
                                {
                                    return Estado.Diferencia;
                                }
                            }
                        }
                        else

                            return Estado.Ok; // OK (ambos son 0 o ambos son no 0 pero diferentes)
                    }
                }
            }

            if (existeSUA && !existeEMA)
                return Estado.SoloSUA; // Solo SUA

            if (!existeSUA && existeEMA)
                return Estado.SoloEMA; // Solo EMA

            return 0;
        }

        private static bool Esmonto(string strSUA)
        {
            if (!string.IsNullOrEmpty(strSUA))
            {
                return decimal.TryParse(strSUA, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out _);
            }
            return false;
        }

        private static List<Entidades.Comparativa.Trabajador> ObtenerTrabajadores(int ejercicio, int mes, SUA sua, Emision emi)
        {
            var resultado = new List<Entidades.Comparativa.Trabajador>();

            string periodoSUA = mes.ToString("00") + ejercicio.ToString(); // "MMYYYY"

            // ===== SUA: Asegurados por periodo =====
            var asegSUA = (sua?.Asegurados ?? new List<Asegurado>())
                .Where(a => (a.Mes ?? "").Trim() == periodoSUA)
                .ToList();

            // ===== EMA: Mensual por mes/ejercicio (ajusta si tu Mensual no tiene Ejercicio) =====
            var menEMA = (emi?.Mensuales ?? new List<Mensual>())
                .Where(m => GetMesNumero(m.Mes) == mes && (!TieneEjercicio(m) || GetEjercicio(m) == ejercicio))
                .ToList();

            // ===== Normalizar NSS y armar universo =====
            var nssTodos = asegSUA.Select(a => LimpiaNss(a.NumeroSeguridadSocial))
                .Union(menEMA.Select(m => LimpiaNss(m.NSS)))
                .Where(n => !string.IsNullOrWhiteSpace(n))
                .Distinct()
                .ToList();

            // Index para acceso rápido
            var idxSUA = asegSUA
                .GroupBy(a => LimpiaNss(a.NumeroSeguridadSocial))
                .ToDictionary(g => g.Key, g => g.First());

            var idxEMA = menEMA
                .GroupBy(m => LimpiaNss(m.NSS))
                .ToDictionary(g => g.Key, g => g.First());

            foreach (var nss in nssTodos)
            {
                idxSUA.TryGetValue(nss, out var a);
                idxEMA.TryGetValue(nss, out var m);

                bool existeSUA = a != null;
                bool existeEMA = m != null;

                string nombreSUA = existeSUA ? (a.Nombre ?? "").Trim() : null;
                string nombreEMA = existeEMA ? (m.Nombre ?? "").Trim() : null;

                // IMPORTANTE: no perder registros que existen SOLO en EMA
                // (si tu Mensual no tiene RegistroPatronal, esto quedará null; en ese caso ajusta el nombre real de la propiedad)
                string rp = a?.RegistroPatronal;

                resultado.Add(new Entidades.Comparativa.Trabajador
                {
                    Mes = mes,

                    RegistroPatronal = rp,

                    NSS_SUA = existeSUA ? a?.NumeroSeguridadSocial : null,
                    NSS_EMA = existeEMA ? m?.NSS : null,
                    ResultadoNSS = ObtenerResultadoS(existeSUA, existeEMA,
                                                   existeSUA ? a?.NumeroSeguridadSocial : null,
                                                   existeEMA ? m?.NSS : null),

                    Nombre_SUA = nombreSUA,
                    Nonmbre_EMA = nombreEMA,
                    ResultadoNombre = ObtenerResultadoS(existeSUA, existeEMA,
                                                      nombreSUA,
                                                      nombreEMA)
                });
            }

            return resultado;
        }

        private static string LimpiaNss(string nss)
        {
            if (string.IsNullOrWhiteSpace(nss)) return "";
            return new string(nss.Where(char.IsDigit).ToArray());
        }

        private static string LimpiarNombre(string nombre)
        {
            string salida = nombre.Replace("Ñ", "#");
            return salida;
        }

        // Soporta Mes en Mensual como int, enum o clase con Numero/Value/Id
        private static int GetMesNumero(object mesObj)
        {
            if (mesObj == null) return 0;
            if (mesObj is int i) return i;

            var t = mesObj.GetType();
            if (t.IsEnum) return Convert.ToInt32(mesObj);

            foreach (var propName in new[] { "Numero", "Value", "Id" })
            {
                var p = t.GetProperty(propName);
                if (p != null)
                {
                    var val = p.GetValue(mesObj);
                    if (val is int ii) return ii;
                    if (val != null && int.TryParse(val.ToString(), out var parsed)) return parsed;
                }
            }

            if (int.TryParse(mesObj.ToString(), out var n)) return n;
            return 0;
        }

        // Si Mensual NO tiene Ejercicio, no lo filtra.
        // Si SÍ tiene, lo filtra.
        private static bool TieneEjercicio(Mensual m)
            => m.GetType().GetProperty("Ejercicio") != null;

        private static int GetEjercicio(Mensual m)
        {
            var p = m.GetType().GetProperty("Ejercicio");
            if (p == null) return 0;
            var val = p.GetValue(m);
            if (val is int i) return i;
            int.TryParse(val?.ToString() ?? "0", out var parsed);
            return parsed;
        }

        // ==========================
        //  EQUIVALENCIAS MOVIMIENTOS
        // ==========================

        private static string Solo2Digitos(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            s = s.Trim();

            // Si viene "01 - ALTA" o "MOV 8" etc., nos quedamos con dígitos
            var dig = new string(s.Where(char.IsDigit).ToArray());
            if (dig.Length == 0) return "";

            // si solo viene "1" o "9", lo normalizamos a "01"/"09"
            if (dig.Length == 1) return dig.PadLeft(2, '0');

            // si viene más largo, tomamos los primeros 2 (o los primeros 2 que aparezcan)
            return dig.Substring(0, 2);
        }

        // Canon: usamos el "idioma" de EMA (01, 09, 07, 02) para empatar llaves
        // Tabla (según tu imagen):
        // SUA: (1 y 8) -> EMA: 1
        // SUA: (0 y 13) -> EMA: 9
        // SUA: 7 -> EMA: 7
        // SUA: 2 -> EMA: 2
        private static readonly Dictionary<string, string> MapSUAtoEMA = new Dictionary<string, string>
        {
            ["01"] = "1",
            ["08"] = "1",

            ["00"] = "9",
            ["13"] = "9",

            ["07"] = "7",
            ["02"] = "2",
        };

        private static string TipoCanonicoDesdeSUA(string tipoSUA)
        {
            var t = Solo2Digitos(tipoSUA);
            return MapSUAtoEMA.TryGetValue(t, out var canon) ? canon : t;
        }

        private static string TipoCanonicoDesdeEMA(string tipoEMA)
        {
            string sal = "";
            if (tipoEMA.Length == 1)
                sal = "0" + tipoEMA;
            else if (tipoEMA.Length == 0)
                sal = "00";

            return Solo2Digitos(sal);
        }

        private static List<Entidades.Comparativa.Movimiento> ObtenerMovimientos(int ejercicio, int mes, SUA sua, Emision emi)
        {
            var resultado = new List<Entidades.Comparativa.Movimiento>();

            string periodoSUA = mes.ToString("00") + ejercicio.ToString(); // "MMYYYY"

            var aseguradosSUA = (sua?.Asegurados ?? new List<Entidades.SUA.Asegurado>())
                .Where(a => (a.Mes ?? "").Trim() == periodoSUA)
                .ToList();

            var movSUA = sua?.Movimientos.Where(x => (x.Mes == periodoSUA)).ToList();

            var movEMA = emi?.Mensuales.Where(m => m.Ejercicio == ejercicio && m.Mes.Numero == mes && !string.IsNullOrWhiteSpace(m.TipodelMovimiento)) // asegura que sea registro de movimiento
                .ToList();
            foreach (Entidades.SUA.Movimiento mov in movSUA)
            {
                Entidades.Emisiones.Mensual mens = movEMA.FirstOrDefault(x => x.NSS == mov.NSS);
                Entidades.SUA.Asegurado a = aseguradosSUA.FirstOrDefault(x => x.Mes == mes.ToString("00") + ejercicio.ToString() && x.NumeroSeguridadSocial == mov.NSS);
                Entidades.Comparativa.Movimiento m = new Entidades.Comparativa.Movimiento(a, mov, mens, mes, ejercicio);
                double sal = 0;
                m.ResultadoSBC = ObtenerResultado(true, a == null ? false : true,
                                               m.SBCSUA,
                                               m.SBCEMA, ref sal);
                m.Diferencia = sal;
                resultado.Add(m);
            }


            return resultado;
        }

        private static string BuildKey(string nss, string tipoMov)
        {
            //string n = LimpiaNss(nss);
            //if (string.IsNullOrWhiteSpace(n)) return "";

            //string t = NormalizaTexto(tipoMov);
            //string f = fecha.HasValue ? fecha.Value.ToString("yyyyMMdd") : "";

            return $"{nss}|{tipoMov}";
        }

        private static string NormalizaTexto(string s)
        {
            return (s ?? "").Trim().ToUpperInvariant();
        }

        private static string EstadoTexto(Estado e)
        {
            switch (e)
            {
                case Estado.Ok: return "OK";
                case Estado.SoloSUA: return "Solo SUA";
                case Estado.SoloEMA: return "Solo EMA";
                case Estado.Diferencia: return "Diferencia";
                default: return e.ToString();
            }
        }

        private static void AplicarFormatoEncabezado(IXLRange rng)
        {
            rng.Style.Font.Bold = true;
            rng.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            rng.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            rng.Style.Alignment.WrapText = true;

            rng.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E79");
            rng.Style.Font.FontColor = XLColor.White;

            rng.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            rng.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        }

        private static void AplicarBordesTabla(IXLRange rng)
        {
            rng.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            rng.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            rng.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        }

        private static void CondicionalEstado(IXLRange colEstado)
        {
            // OK (verde)
            colEstado.AddConditionalFormat()
                .WhenEquals("OK")
                .Fill.SetBackgroundColor(XLColor.FromHtml("#C6EFCE"))
                .Font.SetFontColor(XLColor.FromHtml("#006100"));

            // Otros (rojo)
            colEstado.AddConditionalFormat()
                .WhenEquals("Solo SUA")
                .Fill.SetBackgroundColor(XLColor.FromHtml("#FFC7CE"))
                .Font.SetFontColor(XLColor.FromHtml("#9C0006"));

            colEstado.AddConditionalFormat()
                .WhenEquals("Solo EMA")
                .Fill.SetBackgroundColor(XLColor.FromHtml("#FFC7CE"))
                .Font.SetFontColor(XLColor.FromHtml("#9C0006"));

            colEstado.AddConditionalFormat()
                .WhenEquals("Diferencia")
                .Fill.SetBackgroundColor(XLColor.FromHtml("#FFC7CE"))
                .Font.SetFontColor(XLColor.FromHtml("#9C0006"));
        }

        private static void EscribirTitulo(IXLWorksheet ws, string titulo)
        {
            ws.Cell("B2").Value = "Confronta de bases de datos";
            ws.Cell("B2").Style.Font.Bold = true;
            ws.Cell("B2").Style.Font.FontSize = 16;

            ws.Cell("B4").Value = titulo;
            ws.Cell("B4").Style.Font.Bold = true;
            ws.Cell("B4").Style.Font.FontSize = 12;
        }

        private static string Periodo(int mes, int ejercicio)
        {
            if (ejercicio > 0)
                return mes.ToString("00") + ejercicio.ToString();
            return mes.ToString();
        }

        public static void GenerarExcelComparativo(string rutaSalidaXlsx, Comparativo comp, int ejercicio)
        {
            if (comp == null) throw new ArgumentNullException("comp");

            using (var wb = new XLWorkbook())
            {
                CrearHojaGenerales(wb, comp.Generales ?? new List<General>(), ejercicio);
                CrearHojaTrabajadores(wb, comp.Trabajadores ?? new List<Trabajador>(), ejercicio);
                //CrearHojaNombresMal(wb, comp.Trabajadores ?? new List<Trabajador>(), ejercicio);
                CrearHojaMovimientos(wb, comp.Movimientos ?? new List<Entidades.Comparativa.Movimiento>(), ejercicio);

                wb.SaveAs(rutaSalidaXlsx);
            }
        }

        public static byte[] GenerarExcelComparativoBytes(Comparativo comp, int ejercicio)
        {
            if (comp == null) throw new ArgumentNullException("comp");

            using (var ms = new MemoryStream())
            using (var wb = new XLWorkbook())
            {
                CrearHojaGenerales(wb, comp.Generales ?? new List<General>(), ejercicio);
                CrearHojaTrabajadores(wb, comp.Trabajadores ?? new List<Trabajador>(), ejercicio);
                CrearHojaNombresMal(wb, comp.Trabajadores ?? new List<Trabajador>(), ejercicio);
                CrearHojaMovimientos(wb, comp.Movimientos ?? new List<Entidades.Comparativa.Movimiento>(), ejercicio);

                wb.SaveAs(ms);
                return ms.ToArray();
            }
        }

        private static void CrearHojaGenerales(XLWorkbook wb, List<General> data, int ejercicio)
        {
            var ws = wb.Worksheets.Add("Generales");
            EscribirTitulo(ws, "Información general");

            var headers = new string[]
            {
            "Mes","RP SUA","RP EMA","Resultado",
            "Días cot. SUA","Días cot. EMA","Resultado",
            "N° trab SUA","N° trab EMA","Resultado",
            "PRT SUA","PRT EMA","Resultado"
            };

            int headerRow = 6;

            for (int c = 0; c < headers.Length; c++)
                ws.Cell(headerRow, c + 1).Value = headers[c];

            AplicarFormatoEncabezado(ws.Range(headerRow, 1, headerRow, headers.Length));
            ws.Row(headerRow).Height = 24;

            int r = headerRow + 1;

            foreach (var g in data.OrderBy(x => x.Mes))
            {
                ws.Cell(r, 1).Value = Periodo(g.Mes, ejercicio);

                ws.Cell(r, 2).Value = g.RPSUA;
                ws.Cell(r, 3).Value = g.RPEMA;
                ws.Cell(r, 4).Value = EstadoTexto(g.ResultadoRP);

                ws.Cell(r, 5).Value = g.DiasCotSUA;
                ws.Cell(r, 6).Value = g.DiasCotEMA;
                ws.Cell(r, 7).Value = EstadoTexto(g.ResultadoDias);

                ws.Cell(r, 8).Value = g.NoTrabSUA;
                ws.Cell(r, 9).Value = g.NoTrabEMA;
                ws.Cell(r, 10).Value = EstadoTexto(g.ResultadoNoTrab);

                ws.Cell(r, 11).Value = g.PRTSUA;
                ws.Cell(r, 12).Value = g.PRTEMA;
                ws.Cell(r, 13).Value = EstadoTexto(g.ResultadoPRT);

                r++;
            }

            int lastRow = Math.Max(headerRow + 1, r - 1);
            var tabla = ws.Range(headerRow, 1, lastRow, headers.Length);
            AplicarBordesTabla(tabla);

            ws.Column(11).Style.NumberFormat.Format = "0.00000";
            ws.Column(12).Style.NumberFormat.Format = "0.00000";

            if (lastRow >= headerRow + 1)
            {
                CondicionalEstado(ws.Range(headerRow + 1, 4, lastRow, 4));
                CondicionalEstado(ws.Range(headerRow + 1, 7, lastRow, 7));
                CondicionalEstado(ws.Range(headerRow + 1, 10, lastRow, 10));
                CondicionalEstado(ws.Range(headerRow + 1, 13, lastRow, 13));
            }

            ws.SheetView.FreezeRows(headerRow);
            ws.Columns().AdjustToContents();
            ws.Column(1).Width = Math.Max(ws.Column(1).Width, 10);
        }

        private static void CrearHojaTrabajadores(XLWorkbook wb, List<Trabajador> data, int ejercicio)
        {
            var ws = wb.Worksheets.Add("Trabajadores");
            EscribirTitulo(ws, "Información de trabajadores");

            var headers = new string[]
            {
            "Mes","Registro patronal","NSS SUA","NSS EMA","Resultado",
            "Nombre SUA","Nombre EMA","Resultado"
            };

            int headerRow = 6;

            for (int c = 0; c < headers.Length; c++)
                ws.Cell(headerRow, c + 1).Value = headers[c];

            AplicarFormatoEncabezado(ws.Range(headerRow, 1, headerRow, headers.Length));
            ws.Row(headerRow).Height = 24;

            int r = headerRow + 1;

            foreach (var t in data.OrderBy(x => x.Mes).ThenBy(x => x.RegistroPatronal).ThenBy(x => x.NSS_SUA))
            {
                ws.Cell(r, 1).Value = Periodo(t.Mes, ejercicio);
                ws.Cell(r, 2).Value = t.RegistroPatronal;

                ws.Cell(r, 3).Value = t.NSS_SUA;
                ws.Cell(r, 4).Value = t.NSS_EMA;
                ws.Cell(r, 5).Value = EstadoTexto(t.ResultadoNSS);

                ws.Cell(r, 6).Value = t.Nombre_SUA;
                ws.Cell(r, 7).Value = t.Nonmbre_EMA;
                ws.Cell(r, 8).Value = EstadoTexto(t.ResultadoNombre);

                r++;
            }

            int lastRow = Math.Max(headerRow + 1, r - 1);
            var tabla = ws.Range(headerRow, 1, lastRow, headers.Length);
            AplicarBordesTabla(tabla);

            if (lastRow >= headerRow + 1)
            {
                CondicionalEstado(ws.Range(headerRow + 1, 5, lastRow, 5));
                CondicionalEstado(ws.Range(headerRow + 1, 8, lastRow, 8));
            }

            ws.SheetView.FreezeRows(headerRow);
            ws.Columns().AdjustToContents();
            ws.Column(6).Width = Math.Max(ws.Column(6).Width, 35);
            ws.Column(7).Width = Math.Max(ws.Column(7).Width, 35);
        }

        private static void CrearHojaNombresMal(XLWorkbook wb, List<Trabajador> data, int ejercicio)
        {
            var ws = wb.Worksheets.Add("Nombres escritos mal");
            EscribirTitulo(ws, "Nombres escritos mal");

            var malos = data
                .Where(t => t.ResultadoNombre != Estado.Ok)
                .OrderBy(t => t.Mes).ThenBy(t => t.RegistroPatronal).ThenBy(t => t.NSS_SUA)
                .ToList();

            var headers = new string[]
            {
            "Mes","Registro patronal","NSS SUA","NSS EMA","Resultado",
            "Nombre SUA","Nombre EMA","Resultado"
            };

            int headerRow = 6;

            for (int c = 0; c < headers.Length; c++)
                ws.Cell(headerRow, c + 1).Value = headers[c];

            AplicarFormatoEncabezado(ws.Range(headerRow, 1, headerRow, headers.Length));
            ws.Row(headerRow).Height = 24;

            int r = headerRow + 1;

            foreach (var t in malos)
            {
                ws.Cell(r, 1).Value = Periodo(t.Mes, ejercicio);
                ws.Cell(r, 2).Value = t.RegistroPatronal;

                ws.Cell(r, 3).Value = t.NSS_SUA;
                ws.Cell(r, 4).Value = t.NSS_EMA;
                ws.Cell(r, 5).Value = EstadoTexto(t.ResultadoNSS);

                ws.Cell(r, 6).Value = t.Nombre_SUA;
                ws.Cell(r, 7).Value = t.Nonmbre_EMA;
                ws.Cell(r, 8).Value = EstadoTexto(t.ResultadoNombre);

                r++;
            }

            int lastRow = Math.Max(headerRow + 1, r - 1);
            var tabla = ws.Range(headerRow, 1, lastRow, headers.Length);
            AplicarBordesTabla(tabla);

            if (lastRow >= headerRow + 1)
            {
                CondicionalEstado(ws.Range(headerRow + 1, 5, lastRow, 5));
                CondicionalEstado(ws.Range(headerRow + 1, 8, lastRow, 8));
            }

            ws.SheetView.FreezeRows(headerRow);
            ws.Columns().AdjustToContents();
            ws.Column(6).Width = Math.Max(ws.Column(6).Width, 35);
            ws.Column(7).Width = Math.Max(ws.Column(7).Width, 35);
        }

        private static void CrearHojaMovimientos(XLWorkbook wb, List<Entidades.Comparativa.Movimiento> data, int ejercicio)
        {
            var ws = wb.Worksheets.Add("Movimientos");
            EscribirTitulo(ws, "Información de movimientos");

            var headers = new string[]
            {
            "Mes","Registro patronal","NSS","Tipo mov SUA","Fecha SUA","Fecha EMA","Fecha nómina",
            "SBC SUA","SBC EMA","Resultado","Nombre"
            };

            int headerRow = 6;

            for (int c = 0; c < headers.Length; c++)
                ws.Cell(headerRow, c + 1).Value = headers[c];

            AplicarFormatoEncabezado(ws.Range(headerRow, 1, headerRow, headers.Length));
            ws.Row(headerRow).Height = 24;

            int r = headerRow + 1;

            foreach (var m in data.OrderBy(x => x.Mes).ThenBy(x => x.RegistroPatronal).ThenBy(x => x.NSS))
            {
                ws.Cell(r, 1).Value = Periodo(m.Mes, ejercicio);
                ws.Cell(r, 2).Value = m.RegistroPatronal;
                ws.Cell(r, 3).Value = m.NSS;
                ws.Cell(r, 4).Value = m.TipoMovimientoSUA;

                if (m.FechaSUA.HasValue)
                {
                    ws.Cell(r, 5).Value = m.FechaSUA.Value;
                    ws.Cell(r, 5).Style.DateFormat.Format = "dd/MM/yyyy";
                }
                if (m.FechaEMA.HasValue)
                {
                    ws.Cell(r, 6).Value = m.FechaEMA.Value;
                    ws.Cell(r, 6).Style.DateFormat.Format = "dd/MM/yyyy";
                }
                if (m.FechaNomina.HasValue)
                {
                    ws.Cell(r, 7).Value = m.FechaNomina.Value;
                    ws.Cell(r, 7).Style.DateFormat.Format = "dd/MM/yyyy";
                }

                if (m.SBCSUA.HasValue)
                {
                    ws.Cell(r, 8).Value = m.SBCSUA.Value;
                    ws.Cell(r, 8).Style.NumberFormat.Format = "#,##0.00";
                }

                if (m.SBCEMA.HasValue)
                {
                    ws.Cell(r, 9).Value = m.SBCEMA.Value;
                    ws.Cell(r, 9).Style.NumberFormat.Format = "#,##0.00";
                }

                ws.Cell(r, 10).Value = EstadoTexto(m.ResultadoSBC);
                ws.Cell(r, 11).Value = m.Nombre;

                r++;
            }

            int lastRow = Math.Max(headerRow + 1, r - 1);
            var tabla = ws.Range(headerRow, 1, lastRow, headers.Length);
            AplicarBordesTabla(tabla);

            if (lastRow >= headerRow + 1)
                CondicionalEstado(ws.Range(headerRow + 1, 10, lastRow, 10));

            ws.SheetView.FreezeRows(headerRow);
            ws.Columns().AdjustToContents();
            ws.Column(11).Width = Math.Max(ws.Column(11).Width, 35);
        }
    }
}
