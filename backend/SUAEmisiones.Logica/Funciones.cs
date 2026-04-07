using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using Microsoft.VisualBasic;
using SUAEmisiones.Entidades.Emisiones;
using SUAEmisiones.Entidades.SUA;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using A = DocumentFormat.OpenXml.Drawing;
using Ap = DocumentFormat.OpenXml.ExtendedProperties;
using Thm15 = DocumentFormat.OpenXml.Office2013.Theme;
using Vt = DocumentFormat.OpenXml.VariantTypes;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;
using X15ac = DocumentFormat.OpenXml.Office2013.ExcelAc;

namespace SUAEmisiones.Logica
{
    /// <summary>
    /// Funciones para obtener datos de SUA
    /// </summary>
    public class Funciones
    {

    
        public static bool IsFileinUse(FileInfo file)
        {
            FileStream stream = null;

            try
            {
                stream = file.Open(FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            }
            catch (IOException)
            {
                //the file is unavailable because it is:
                //still being written to
                //or being processed by another thread
                //or does not exist (has already been processed)
                return true;
            }
            finally
            {
                if (stream != null)
                    stream.Close();
            }
            return false;
        }

        /// <summary>
        /// Devuelve un listado de objeto de tipo SUA con los datos encontrados del archivo determinado
        ///
        /// Al obtener este método debe validarse si los elementos de tipo SUA no contienen elementos los generic list "Errores"
        /// </summary>
        /// <param name="Ruta">Directorio a procesar</param>
        /// <returns></returns>
        public List<SUA> ProcesarDirectorio(string Ruta)

        {

            List<SUA> lst = new List<SUA>();

            DirectoryInfo dir = new DirectoryInfo(Ruta);

            //Recorre los subdirectorios de forma recursiva
            foreach (DirectoryInfo d in dir.EnumerateDirectories())
            {
                foreach (SUA s in ProcesarDirectorio(d.FullName))
                {
                    lst.Add(s);
                }
            }

            //Ejecuta el metodo de procesar archivo por cada archivo con extension .SUA
            foreach (FileInfo fi in dir.EnumerateFiles("*.SUA"))
            {
                lst.Add(ProcesarArchivoSUA(fi.FullName));
            }

            return lst;

        }



        /// <summary>
        /// Devuelve objeto de tipo SUA con los datos encontrados del archivo determinado
        ///
        /// Al obtener este método debe validarse si no contiene elementos el generic list Errores
        /// </summary>
        /// <param name="Ruta">Ruta del archivo</param>
        /// <returns></returns>

        public SUA ProcesarArchivoSUA(string Ruta)

        {

            Thread.CurrentThread.CurrentCulture = new CultureInfo("es-MX");

            Thread.CurrentThread.CurrentUICulture = new CultureInfo("es-MX");

            SUA sua = new SUA(Ruta);

            string lines;

            int poslinea = 0;

            //abre el archivo

            using (StreamReader sr = new StreamReader(Ruta, System.Text.Encoding.Default))
            {

                //Obtiene todo el contenido del archivo

                lines = sr.ReadToEnd();



                List<string> listas = new List<string>();

                List<Dato> Filas = new List<Dato>();

                //configura las posicioness de la tabla Registros patronales

                Dictionary<int, int> Posiciones02 = new Dictionary<int, int>();

                #region Posiciones 02

                Posiciones02.Add(0, 11);//RP
                Posiciones02.Add(11, 13);//RFC
                Posiciones02.Add(24, 4);//Ejercicio
                Posiciones02.Add(28, 2);//Mes
                Posiciones02.Add(30, 6);//Folio disco
                Posiciones02.Add(36, 50);//Nombre
                Posiciones02.Add(86, 80);//Domicilio
                Posiciones02.Add(166, 2);//Entidad federativa
                Posiciones02.Add(168, 5);//CP
                Posiciones02.Add(173, 15);//Telefono
                Posiciones02.Add(188, 7);//Prima Riesgo
                Posiciones02.Add(195, 6);//Inicio Viegencia PrimaRiesgos
                Posiciones02.Add(201, 40);//Actividad
                Posiciones02.Add(241, 2);//Delegacion
                Posiciones02.Add(243, 2);//SubDelegacion
                Posiciones02.Add(245, 1);//AreaGeografica
                Posiciones02.Add(250, 7);//Dias Cotizados
                Posiciones02.Add(257, 9);//Numero de Trabajadores







                #endregion



                //configura las posicioness de la tabla Asegurados

                Dictionary<int, int> Posiciones03 = new Dictionary<int, int>();

                #region Posiciones 03
                Posiciones03.Add(0, 11);//RegistroPatronal
                Posiciones03.Add(11, 13);//RFCPatrón
                Posiciones03.Add(24, 6);//Fecha
                Posiciones03.Add(30, 11);//NumeroSeguridadSocial
                Posiciones03.Add(41, 13);//RFCAsegurado
                Posiciones03.Add(54, 18);//CURP
                Posiciones03.Add(72, 10);//NumeroCreditoInfonavit
                Posiciones03.Add(82, 8);//Fecha del inicio del credito
                Posiciones03.Add(92, 50);//Nombre
                Posiciones03.Add(142, 7);//SDI
                Posiciones03.Add(149, 1);//TipoTrabajador
                Posiciones03.Add(150, 1);//TipoJornada
                Posiciones03.Add(151, 2);//DiasMes
                Posiciones03.Add(153, 2);//DiasIncapacidad
                Posiciones03.Add(155, 2);//Ausentismos
                Posiciones03.Add(157, 7);//CuotaFija
                Posiciones03.Add(164, 7);//Excedente
                Posiciones03.Add(171, 7);//PrestacionesenDinero
                Posiciones03.Add(178, 7);//GastosMédicosPensionados
                Posiciones03.Add(185, 7);//RiesgoTrabajo
                Posiciones03.Add(192, 7);//InvalidezyVida
                Posiciones03.Add(199, 7);//Guarderias
                Posiciones03.Add(206, 7);//ActualizacionyRecargos
                Posiciones03.Add(213, 2);//DiasBimestre
                Posiciones03.Add(215, 2);//IncapacidadesBimestre
                Posiciones03.Add(217, 2);//AusentismoBimestre
                Posiciones03.Add(219, 7);//RetiroPatronal
                Posiciones03.Add(226, 7);//ActualizacionRecargosBimestral
                Posiciones03.Add(233, 7);//CesantiayVejezPatronal
                Posiciones03.Add(240, 7);//CesantiayVejezTrabajador
                Posiciones03.Add(247, 7);//ActualizacionyRecargosBimestral
                Posiciones03.Add(254, 7);//AportaciónVoluntaria
                Posiciones03.Add(261, 7);//Aportación
                Posiciones03.Add(268, 7);//Amortización


                #endregion



                //configura las posicioness de la tabla Movimientos

                Dictionary<int, int> Posiciones04 = new Dictionary<int, int>();
                Dictionary<int, int> PosicionesD04 = new Dictionary<int, int>();

                #region Posiciones 04

                Posiciones04.Add(0, 11);//Registro Patronal
                PosicionesD04.Add(0, 11);//Numero de Seguridad Social
                PosicionesD04.Add(11, 2);//Tipo Movimiento
                PosicionesD04.Add(13, 8);//Fecha Movimiento
                PosicionesD04.Add(21, 8);//Folio de incapacidad
                PosicionesD04.Add(29, 2);//Dias
                PosicionesD04.Add(31, 7);//SDI

                #endregion



                //configura las posicioness de la tabla Subtotales

                Dictionary<int, int> Posiciones05 = new Dictionary<int, int>();

                #region Posiciones 05
                Posiciones05.Add(0, 11);//RP
                Posiciones05.Add(11, 13);//RFC
                Posiciones05.Add(24, 6);//Fecha
                Posiciones05.Add(30, 6);//Folio SUA
                Posiciones05.Add(56, 9);//CuotaFija
                Posiciones05.Add(65, 9);//Excedente
                Posiciones05.Add(74, 9);//PrestacionesenDinero
                Posiciones05.Add(83, 9);//GastosMédicosPensionados
                Posiciones05.Add(92, 9);//RiesgoTrabajo
                Posiciones05.Add(101, 9);//InvalidezyVida
                Posiciones05.Add(110, 9);//Guarderias
                Posiciones05.Add(119, 11);//SubTotalIMSS
                Posiciones05.Add(130, 9);//ActualizacionIMSS
                Posiciones05.Add(139, 9);//RecargosIMSS
                Posiciones05.Add(148, 9);//Retiro
                Posiciones05.Add(157, 9);//CesantiaYVejez
                Posiciones05.Add(166, 11);//SubtotalRCV
                Posiciones05.Add(177, 10);//ActualizacionRCV
                Posiciones05.Add(187, 10);//RecargosRCV
                Posiciones05.Add(197, 9);//AportacionVoluntaria
                Posiciones05.Add(206, 9);//AportacionSinCredito
                Posiciones05.Add(215, 9);//AportacionConCredito
                Posiciones05.Add(224, 9);//Amortización
                Posiciones05.Add(233, 10);//ActualizacionINFONAVIT
                Posiciones05.Add(243, 10);//RecargosINFONAVIT
                Posiciones05.Add(253, 10);//Multas





                #endregion



                //configura las posicioness de la tabla Totales

                Dictionary<int, int> Posiciones06 = new Dictionary<int, int>();

                #region Posiciones 06

                //Posiciones06.Add(0, 12);

                //Posiciones06.Add(12, 12);

                //Posiciones06.Add(30, 6);

                //Posiciones06.Add(56, 8);

                //Posiciones06.Add(64, 2);

                //Posiciones06.Add(68, 14);

                //Posiciones06.Add(82, 12);

                //Posiciones06.Add(94, 12);

                //Posiciones06.Add(106, 12);

                Posiciones06.Add(0, 11);//RP
                Posiciones06.Add(11, 13);//RFC
                Posiciones06.Add(24, 6);//Fecha
                Posiciones06.Add(30, 6);//Folio SUA
                Posiciones06.Add(56, 8);//Fecha pago
                Posiciones06.Add(64, 2);//NoDisco
                Posiciones06.Add(70, 12);//SubtotalIMSS
                Posiciones06.Add(82, 12);//Subtotal RCV
                Posiciones06.Add(94, 12);//Aportacion sin credito
                Posiciones06.Add(106, 12);//Aportacion con credito y amortizacion



                #endregion



                //Divide todo el contenido del arhchivo en lineas de 295 caracteres de largo

                for (int letra = 0; letra < lines.Length; letra += 295)

                {

                    listas.Add(lines.Substring(letra, 295));

                }

                //Rellena el objeto de Filas con el tipo de dato y la información a procesar

                foreach (string lista in listas)

                {

                    Filas.Add(new Dato(lista.Substring(0, 2), lista.Substring(2, lista.Length - 2)));

                }

                //Recorre cada fila y procesa sus columnas segun el tipo de dato

                foreach (Dato k in Filas)

                {

                    //Elije el tipo de dato

                    switch (k.Tipo)

                    {

                        case "02"://Registro Patronales

                            poslinea++;

                            #region Patronal

                            Patronal p = new Patronal();

                            int pos02 = 0;

                            //Se refcorren las configuraciones de campos

                            foreach (KeyValuePair<int, int> c in Posiciones02)

                            {

                                pos02++;

                                try

                                {

                                    switch (pos02)

                                    {

                                        case 1:

                                            p.RegistroPatronal = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 2:

                                            p.RFC = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 3:

                                            sua.Ejercicio = int.Parse(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 4:

                                            sua.Mes = new Entidades.SUA.Mes(int.Parse(k.Informacion.Substring(c.Key, c.Value).Trim()));

                                            break;

                                        case 5:

                                            p.FolioDisco = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 6:

                                            p.Nombre = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 7:

                                            p.Domicilio = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 8:

                                            p.EntidadFederativa = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 9:

                                            p.CP = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 10:

                                            p.Telefono = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 11:

                                            p.PrimaRiesgos = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 12:


                                            string sfech = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            p.InicioVigenciaPrimaRiesgos = new DateTime(int.Parse(sfech.Substring(0, 4)), int.Parse(sfech.Substring(4, 2)), 1);

                                            break;

                                        case 13:

                                            p.Actividad = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;



                                        case 14:

                                            p.Delegacion = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 15:

                                            p.SubDelegacion = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 16:

                                            p.AreaGeografica = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 17:

                                            p.DiasCotizados = Int64.Parse(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 18:

                                            p.NumeroTrabajadores = Int64.Parse(k.Informacion.Substring(c.Key, c.Value).Trim().Replace("N", ""));

                                            break;

                                    }

                                }

                                catch (Exception ex)

                                {

                                    sua.Errores.Add(new Entidades.SUA.Error(Ruta, "02", poslinea, pos02, k.Informacion.Substring(c.Key, c.Value).Trim(), ex));

                                }

                            }

                            sua.Patronales.Add(p);

                            #endregion

                            break;

                        case "03"://Asegurados

                            poslinea++;

                            #region Asegurado

                            Asegurado a = new Asegurado();

                            int pos03 = 0;

                            //Se refcorren las configuraciones de campos

                            foreach (KeyValuePair<int, int> c in Posiciones03)
                            {
                                pos03++;

                                try
                                {
                                    switch (pos03)
                                    {
                                        case 1:
                                            a.RegistroPatronal = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 2:
                                            a.RFCPatrón = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 3:
                                            a.Mes = k.Informacion.Substring(c.Key, c.Value).Trim().Replace("/", "Ñ").Replace("$", " ");
                                            break;
                                        case 4:
                                            a.NumeroSeguridadSocial = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 5:
                                            a.RFCAsegurado = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 6:
                                            a.CURP = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;

                                        case 7:
                                            a.CreditoInfonavit = k.Informacion.Substring(c.Key, c.Value).Trim().Replace("/", "Ñ").Replace("$", " ");

                                            break;

                                        case 8:
                                            string sfecinic = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            if (!string.IsNullOrEmpty(sfecinic))
                                            {
                                                a.FechaInicioCredito = new DateTime(int.Parse(sfecinic.Substring(0, 4)), int.Parse(sfecinic.Substring(4, 2)), 1);
                                            }
                                            break;

                                        case 9:
                                            a.Nombre = k.Informacion.Substring(c.Key, c.Value).Trim().Replace("/", "Ñ").Replace("$", " ");
                                            break;

                                        case 10:
                                            string val = k.Informacion.Substring(142, c.Value).Trim();
                                            a.SDI = ConvierteMonto(val);

                                            break;



                                        case 11:
                                            string sval = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            a.TipoTrabajador = sval;
                                            break;

                                        case 12:
                                            a.TipoJornada = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 13:
                                            int.TryParse(k.Informacion.Substring(c.Key, c.Value).Trim(), out int dias);
                                            a.DiasMes = dias;
                                            break;

                                        case 14:
                                            int.TryParse(k.Informacion.Substring(c.Key, c.Value).Trim(), out int diasi);

                                            a.DiasIncapacidad = diasi;
                                            break;
                                        case 15:
                                            a.Ausentismos = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 16:
                                            a.CuotaFija = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 17:
                                            a.Excedente = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 18:
                                            a.PrestacionesenDinero = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 19:
                                            a.GastosMédicosPensionados = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 20:
                                            a.RiesgoTrabajo = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 21:
                                            a.InvalidezyVida = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 22:
                                            a.Guarderias = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 23:
                                            a.ActualizacionyRecargos = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 24:
                                            a.DiasBimestre = int.Parse(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 25:
                                            a.IncapacidadesBimestre = decimal.Parse(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 26:
                                            a.AusentismoBimestre = decimal.Parse(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 27:
                                            a.RetiroPatronal = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 28:
                                            a.ActualizacionRecargosBimestral = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 29:
                                            a.CesantiayVejezPatronal = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 30:
                                            a.CesantiayVejezTrabajador = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 31:
                                            a.ActualizacionyRecargosBimestral = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 32:
                                            string texto = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            a.AportaciónVoluntaria = ConvierteMonto(texto);

                                            break;

                                        case 33:
                                            a.Aportación = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 34:
                                            a.Amortización = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;
                                    }

                                }

                                catch (Exception ex)

                                {

                                    sua.Errores.Add(new Entidades.SUA.Error(Ruta, "03", poslinea, pos03, k.Informacion.Substring(c.Key, c.Value).Trim(), ex));

                                }

                            }

                            sua.Asegurados.Add(a);

                            #endregion

                            break;

                        case "04"://Movimientos



                            #region Movimiento

                            List<string> lstmovs = new List<string>();

                            int pos04 = 0;

                            string rpMov = k.Informacion.Substring(0, 11);
                            //string nssMov = k.Informacion.Substring(11, 11);

                            string movimientoslinea = k.Informacion.Substring(11, k.Informacion.Length - 11);



                            for (int movs = 0; movs < movimientoslinea.Length; movs += 38)
                            {
                                try
                                {
                                    lstmovs.Add(movimientoslinea.Substring(movs, 38));
                                }
                                catch
                                {
                                    break;
                                }
                            }

                            string valor = "";

                            foreach (string mov in lstmovs)
                            {
                                poslinea++;

                                if (mov.Trim() == "")
                                    continue;

                                pos04 = 0;

                                Movimiento m = new Movimiento
                                {
                                    RegistroPatronal = rpMov,
                                    //NSS = nssMov
                                };

                                try

                                {

                                    //Se refcorren las configuraciones de campos

                                    foreach (KeyValuePair<int, int> c in PosicionesD04)
                                    {
                                        pos04++;
                                        valor = mov.Substring(c.Key, c.Value).Trim();
                                        switch (pos04)
                                        {
                                            case 1:
                                                m.NSS = mov.Substring(c.Key, c.Value).Trim();

                                                break;
                                            case 2:
                                                m.TipoMovimiento = mov.Substring(c.Key, c.Value).Trim();

                                                break;

                                            case 3:

                                                string sfecmov = mov.Substring(c.Key, c.Value).Trim();

                                                if (!string.IsNullOrEmpty(sfecmov))
                                                {
                                                    m.FechaMovimiento = new DateTime(int.Parse(sfecmov.Substring(0, 4)), int.Parse(sfecmov.Substring(4, 2)), int.Parse(sfecmov.Substring(6, 2)));
                                                }
                                                break;

                                            case 4:

                                                switch (m.TipoMovimiento)
                                                {
                                                    case "12":
                                                        m.FolioIncapacidad = mov.Substring(c.Key, c.Value).Trim();
                                                        break;
                                                    case "15":
                                                    case "16":
                                                    case "17":
                                                    case "18":
                                                    case "19":
                                                        m.sValorDescuento = mov.Substring(c.Key, c.Value).Trim();
                                                        break;
                                                }
                                                break;

                                            case 5:

                                                switch (m.TipoMovimiento)
                                                {
                                                    case "11":
                                                    case "12":
                                                        m.Dias = decimal.Parse(mov.Substring(c.Key, c.Value).Trim());
                                                        break;
                                                    case "15":
                                                    case "16":
                                                    case "17":
                                                    case "18":
                                                    case "19":
                                                        m.TipoDescuento = mov.Substring(c.Key, c.Value).Trim();
                                                        switch (m.TipoDescuento)
                                                        {
                                                            case "01":
                                                                m.ValorDescuento = (decimal.Parse(m.sValorDescuento.Trim().Substring(0, 2) + m.sValorDescuento.Trim().Substring(2, 2)));
                                                                break;
                                                            case "02":
                                                                string decimalp = m.sValorDescuento.Substring(m.sValorDescuento.Length - 2, 2);
                                                                string enterop = m.sValorDescuento.Substring(0, m.sValorDescuento.Length - 3);
                                                                string salida = enterop + "." + decimalp;
                                                                m.ValorDescuento = decimal.Parse(salida);
                                                                break;
                                                            case "03":
                                                                string decimalp3 = m.sValorDescuento.Substring(m.sValorDescuento.Length - 4, 4);
                                                                string enterop3 = m.sValorDescuento.Substring(0, m.sValorDescuento.Length - 5);
                                                                string salida3 = enterop3 + "." + decimalp3;
                                                                m.ValorDescuento = decimal.Parse(salida3);
                                                                break;
                                                        }
                                                        break;
                                                }
                                                break;

                                            case 6:
                                                m.SDI = ConvierteMonto(mov.Substring(c.Key, c.Value).Trim());
                                                break;
                                        }
                                    }
                                    sua.Movimientos.Add(m);
                                }
                                catch (Exception ex)
                                {
                                    sua.Errores.Add(new Entidades.SUA.Error(Ruta, "04", poslinea, pos04, valor, ex));
                                }
                            }

                            #endregion

                            break;

                        case "05"://Subtotales

                            poslinea++;

                            #region Subtotal

                            Subtotal st = new Subtotal();

                            int pos05 = 0;

                            foreach (KeyValuePair<int, int> c in Posiciones05)
                            {
                                pos05++;

                                try
                                {
                                    switch (pos05)
                                    {
                                        case 1:
                                            st.RegistroPatronal = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;

                                        case 2:
                                            st.RFC = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;
                                        case 3:
                                            st.Mes = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 4:
                                            st.FolioSUA = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 5:

                                            st.CuotaFija = Decimales(k.Informacion.Substring(c.Key, c.Value).Trim());
                                            break;
                                        case 6:
                                            st.Excedente = Decimales(k.Informacion.Substring(c.Key, c.Value).Trim());
                                            break;
                                        case 7:
                                            st.PrestacionesenDinero = Decimales(k.Informacion.Substring(c.Key, c.Value).Trim());
                                            break;
                                        case 8:
                                            st.GastosMedicosPensionados = Decimales(k.Informacion.Substring(c.Key, c.Value).Trim());
                                            break;
                                        case 9:
                                            st.RiesgodeTrabajo = Decimales(k.Informacion.Substring(c.Key, c.Value).Trim());
                                            break;
                                        case 10:
                                            st.InvalidezyVida = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());
                                            break;

                                        case 11:
                                            st.Guarderias = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 12:
                                            st.SubTotalIMSS = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 13:
                                            st.ActualizacionIMSS = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 14:
                                            st.RecargosIMSS = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 15:
                                            st.Retiro = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 16:
                                            st.CesantiayVejez = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 17:
                                            st.SubtotalRCV = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());
                                            break;

                                        case 18:
                                            st.ActualizacionRCV = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 19:



                                            st.RecargosRCV = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 20:



                                            st.AportacionVoluntaria = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 21:



                                            st.AportacionsinCredito = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 22:



                                            st.AportacionconCredito = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 23:



                                            st.Amortizacion = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 24:



                                            st.ActInfonavit = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 25:



                                            st.RecargosInfonavit = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 26:



                                            st.Multas = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;


                                    }

                                }

                                catch (Exception ex)

                                {

                                    sua.Errores.Add(new Entidades.SUA.Error(Ruta, "05", poslinea, pos05, k.Informacion.Substring(c.Key, c.Value).Trim(), ex));

                                }

                            }

                            sua.Subtotales.Add(st);

                            #endregion

                            break;

                        case "06"://Totales

                            poslinea++;

                            #region Total

                            Total t = new Total();

                            int pos06 = 0;

                            foreach (KeyValuePair<int, int> c in Posiciones06)

                            {

                                pos06++;

                                try

                                {

                                    switch (pos06)

                                    {

                                        case 1:



                                            t.RegistroPatronal = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 2:



                                            t.RFC = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;
                                        case 3:
                                            t.Mes = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 4:
                                            t.FolioSUA = k.Informacion.Substring(c.Key, c.Value).Trim();

                                            break;

                                        case 5:
                                            t.FechaPago = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 6:
                                            t.NoDisco = k.Informacion.Substring(c.Key, c.Value).Trim();
                                            break;
                                        case 7:

                                            t.SubTotalIMSS = decimal.Parse(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 8:
                                            t.SubTotalRCV = decimal.Parse(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 9:
                                            t.Aportacionsincredito = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;

                                        case 10:

                                            t.AportacionconcreditoyAmort = ConvierteMonto(k.Informacion.Substring(c.Key, c.Value).Trim());

                                            break;




                                    }

                                }

                                catch (Exception ex)

                                {

                                    sua.Errores.Add(new Entidades.SUA.Error(Ruta, "06", poslinea, pos06, k.Informacion.Substring(c.Key, c.Value).Trim(), ex));

                                }

                            }

                            sua.Totales.Add(t);

                            #endregion

                            break;

                    }

                }

            }
            if (sua.Mes != null)
            {
                string sMes = sua.Mes.Numero.ToString("00") + sua.Ejercicio.ToString();

                foreach (Patronal p in sua.Patronales)
                {
                    p.Ejercicio = sua.Ejercicio;
                    p.Mes = sMes;
                }
                foreach (Asegurado a in sua.Asegurados)
                {
                    a.Ejercicio = sua.Ejercicio;
                    a.Mes = sMes;
                }
                foreach (Movimiento m in sua.Movimientos)
                {
                    m.Ejercicio = sua.Ejercicio;
                    m.Mes = sMes;
                }
                foreach (Subtotal s in sua.Subtotales)
                {
                    s.Ejercicio = sua.Ejercicio;
                    s.Mes = sMes;
                }
                foreach (Total t in sua.Totales)
                {
                    t.Ejercicio = sua.Ejercicio;
                    t.Mes = sMes;
                }
            }

            return sua;

        }

        private decimal Decimales(string v)
        {
            string sdec, sent = "";
            sent = v.Substring(0, v.Length - 2);

            sdec = v.Substring(v.Length - 2, 2);
            string salida = sent + "." + sdec;
            return decimal.Parse(salida);
        }

        public Emision ProcesarArchivoEmision(string Ruta)
        {
            Emision emi = new Emision();
            emi.Mensuales = new List<Mensual>();
            emi.Bimestrales = new List<Bimestral>();
            emi.Errores = new List<Entidades.Emisiones.Error>();

            if (Ruta != "")
            {
                string archivo = "";


                //using (ZipFile zip = ZipFile.Read(Ruta))
                //{

                //    foreach (ZipEntry file in zip.Entries)
                //    {

                //        using (Stream sf = file.OpenReader())
                //        {
                //            using (Stream filec = File.Create(directorio + "\\Conversiones\\" + Path.GetFileName(file.FileName)))
                //            {
                //                CopyStream(sf, filec);
                //            }
                //        }
                archivo = Utilidades.Excel03to07(Ruta);
                //
                try
                {
                    CargaDatos(archivo, ref emi);
                    File.Delete(archivo);
                }
                catch
                {
                }
                //File.Delete(archivo);
                //    }

                //}
            }
            return emi;
        }

        public List<Emision> ProcesarDirectorioEmisiones(string Ruta)

        {

            List<Emision> lst = new List<Emision>();

            DirectoryInfo dir = new DirectoryInfo(Ruta);

            //Recorre los subdirectorios de forma recursiva
            foreach (DirectoryInfo d in dir.EnumerateDirectories())
            {
                foreach (Emision s in ProcesarDirectorioEmisiones(d.FullName))
                {
                    lst.Add(s);
                }
            }

            //Ejecuta el metodo de procesar archivo por cada archivo con extension .SUA
            foreach (FileInfo fi in dir.EnumerateFiles("*.xls"))
            {
                lst.Add(ProcesarArchivoEmision(fi.FullName));
            }

            return lst;

        }


        public static void CargaDatos(string filename, ref Emision emi)
        {
            int poscampo = 0;
            string nombre = "";
            int pos = -1;
            string val = "";
            try
            {


                //if (Utilidades.IsFileinUse(new System.IO.FileInfo(filename)))
                //{

                //    return;
                //}

                using (SpreadsheetDocument doc = SpreadsheetDocument.Open(filename, false))
                {

                    WorkbookPart workbookPart = doc.WorkbookPart;
                    IEnumerable<Sheet> sheets = doc.WorkbookPart.Workbook.GetFirstChild<Sheets>().Elements<Sheet>();


                    foreach (Sheet sheet in sheets)
                    {
                        string relationshipId = sheet.Id.Value;
                        nombre = sheet.GetAttribute("name", "").Value.Trim();
                        WorksheetPart worksheetPart = (WorksheetPart)doc.WorkbookPart.GetPartById(relationshipId);
                        Worksheet workSheet = worksheetPart.Worksheet;
                        IEnumerable<SheetData> datas = workSheet.Descendants<SheetData>();
                        SheetData sheetData = datas.First();
                        IEnumerable<Row> rowsem = sheetData.Descendants<Row>();

                        if (nombre.StartsWith("Emisión"))
                        {
                            int posrp = -1;
                            int contadorp = -1;
                            foreach (Row row in rowsem)
                            {
                                contadorp++;
                                foreach (Cell cell in row.Descendants<Cell>())
                                {
                                    val = GetCellValue(doc, cell).Trim();

                                    string col = GetColumnName(cell.CellReference.Value);

                                    if (posrp == -1)
                                    {
                                        if (col == "A")
                                        {
                                            if (val == "Registro Patronal")
                                            {
                                                posrp = contadorp;
                                            }
                                        }
                                    }
                                    if (posrp > -1 && contadorp == posrp && col == "B")
                                    {
                                        emi.RegistroPatronal = val;
                                        break;
                                    }
                                }
                                if (emi.RegistroPatronal == "")
                                    continue;
                                else
                                    break;
                            }
                        }

                        string[] posiciones = nombre.Split(" ".ToCharArray());
                        if (posiciones.Count() < 4)
                            continue;
                        int ejercicio = Convert.ToInt32(posiciones[3]);
                        Entidades.Emisiones.Mes m = new Entidades.Emisiones.Mes(posiciones[2]);

                        int filatitulos = -1;
                        bool titulosenontrados = false;

                        IEnumerable<Row> rowstit = sheetData.Descendants<Row>();
                        foreach (Row row in rowstit)
                        {
                            filatitulos++;
                            foreach (Cell cell in row.Descendants<Cell>())
                            {
                                val = GetCellValue(doc, cell).Trim();

                                string col = GetColumnName(cell.CellReference.Value);
                                if (col == "A")
                                {
                                    if (val == "NSS")
                                    {
                                        titulosenontrados = true;
                                        goto cont;
                                    }
                                }
                            }
                        }
                    cont:
                        if (!titulosenontrados)
                        {
                            throw new Exception("No se encontro la fila NSS");
                        }
                        int todos = rowstit.Count();
                        pos = -1;

                        foreach (Row row in rowstit)
                        {

                            pos++;
                            if (pos <= filatitulos)
                                continue;
                            //int porcentaje = Convert.ToInt32((((pos+1) * 100) / todos));
                            Mensual ms = new Mensual();
                            Bimestral bs = new Bimestral();

                            poscampo = 0;
                            foreach (Cell cell in row.Descendants<Cell>())
                            {
                                poscampo++;
                                try
                                {

                                    //FuncionesD.Mensaje(indicador, "Cargando..." + pos.ToString() + " de " + todos + " " + porcentaje.ToString() + "%");
                                    val = GetCellValue(doc, cell).Trim();
                                    DateTime? dtm = null;
                                    DateTime dtval = new DateTime();
                                    bool primerafecha = true;
                                    string col = GetColumnName(cell.CellReference.Value);
                                    if (poscampo == 1 && col != "A")
                                    {
                                        break;
                                    }
                                    if (col == "E")
                                    {
                                        if (val == "-" || val == "" || val == "0")
                                            continue;
                                        Thread.CurrentThread.CurrentCulture = new CultureInfo("es-MX");
                                        Thread.CurrentThread.CurrentUICulture = new CultureInfo("es-MX");

                                        if (val.Trim().Length == 11 || val.Trim().Length == 10)
                                        {
                                            string[] MonthNames = CultureInfo.CurrentCulture.DateTimeFormat.MonthNames;
                                            int mes = -1;
                                            string[] dvals = val.Trim().ToLower().Split("/".ToCharArray());

                                            foreach (string smes in MonthNames)
                                            {
                                                mes++;
                                                if (smes.StartsWith(dvals[1]))
                                                {
                                                    break;
                                                }
                                            }

                                            //string sanio
                                            int año = Convert.ToInt32(dvals[2]);
                                            int dia = Convert.ToInt32(dvals[0]);
                                            DateTime d = new DateTime(año, mes + 1, dia);
                                            val = d.ToString("yyyy/MM/dd");
                                        }
                                        if (!DateTime.TryParse(val, out dtval))
                                        {

                                            primerafecha = false;
                                            if (double.TryParse(val, out double dblVal))
                                            {
                                                dtm = DateTime.FromOADate(dblVal);

                                            }
                                        }
                                        else
                                        {
                                            primerafecha = true;
                                        }
                                    }

                                    if (nombre.StartsWith("Movimientos EMA"))
                                    {
                                        if (ms.Ejercicio == 0 || ms.Mes == null)
                                        {
                                            if (m != null)
                                            {
                                                ms.Ejercicio = ejercicio;
                                                ms.Mes = m;
                                            }
                                        }
                                        switch (poscampo)
                                        {
                                            case 1:
                                                ms.NSS = val;
                                                break;
                                            case 2:
                                                ms.Nombre = val;
                                                break;
                                            case 3:
                                                ms.OrigendelMovimiento = val;
                                                break;
                                            case 4:
                                                ms.TipodelMovimiento = val;
                                                break;
                                            case 5:
                                                if (primerafecha)
                                                {
                                                    ms.FechadelMovimiento = dtval;
                                                }
                                                else
                                                {
                                                    ms.FechadelMovimiento = dtm.Value;
                                                }

                                                break;
                                            case 6:
                                                ms.Días = int.Parse(val);
                                                break;
                                            case 7:
                                                ms.SalarioDiario = double.Parse(val);
                                                break;
                                            case 8:
                                                ms.CuotaFija = double.Parse(val);
                                                break;
                                            case 9:
                                                ms.ExcedentePatronal = double.Parse(val);
                                                break;
                                            case 10:
                                                ms.ExcedenteObrero = double.Parse(val);
                                                break;
                                            case 11:
                                                ms.PrestacionesenDineroPatronal = double.Parse(val);
                                                break;
                                            case 12:
                                                ms.PrestacionesenDineroObrero = double.Parse(val);
                                                break;
                                            case 13:
                                                ms.GastosMédicosyPensionadosPatronal = double.Parse(val);
                                                break;
                                            case 14:
                                                ms.GastosMédicosyPensionadosObrero = double.Parse(val);
                                                break;
                                            case 15:
                                                ms.RiesgosdeTrabajo = double.Parse(val);
                                                break;
                                            case 16:
                                                ms.InvalidezyVidaPatronal = double.Parse(val);
                                                break;
                                            case 17:
                                                ms.InvalidezyVidaObrero = double.Parse(val);
                                                break;
                                            case 18:
                                                ms.GuarderíasyPrestacionesSociales = double.Parse(val);
                                                break;
                                            case 19:
                                                ms.Total = double.Parse(val);
                                                break;

                                        }
                                    }
                                    if (nombre.StartsWith("Movimientos EBA"))
                                    {
                                        if (val == "-" || val == "" || val == "0")
                                            continue;

                                        if (bs.Ejercicio == 0 || bs.Bimestre == 0)
                                        {
                                            if (m != null)
                                            {
                                                bs.Ejercicio = ejercicio;
                                                switch (m.Numero)
                                                {
                                                    case 1:
                                                    case 2:
                                                        bs.Bimestre = 1;
                                                        break;

                                                    case 3:
                                                    case 4:
                                                        bs.Bimestre = 2;
                                                        break;

                                                    case 5:
                                                    case 6:
                                                        bs.Bimestre = 3;
                                                        break;

                                                    case 7:
                                                    case 8:
                                                        bs.Bimestre = 4;
                                                        break;

                                                    case 9:
                                                    case 10:
                                                        bs.Bimestre = 5;
                                                        break;

                                                    case 11:
                                                    case 12:
                                                        bs.Bimestre = 6;
                                                        break;
                                                }
                                            }
                                        }
                                        switch (poscampo)
                                        {
                                            case 1:
                                                bs.NSS = val;
                                                break;
                                            case 2:
                                                bs.Nombre = val;
                                                break;
                                            case 3:
                                                bs.OrigendelMovimiento = val;
                                                break;
                                            case 4:
                                                bs.TipodelMovimiento = val;
                                                break;
                                            case 5:
                                                if (primerafecha)
                                                {
                                                    bs.FechadelMovimiento = dtval;
                                                }
                                                else
                                                {
                                                    bs.FechadelMovimiento = dtm.Value;
                                                }
                                                break;
                                            case 6:
                                                bs.Días = int.Parse(val);
                                                break;
                                            case 7:
                                                bs.SalarioDiario = double.Parse(val);
                                                break;
                                            case 8:
                                                bs.Retiro = double.Parse(val);
                                                break;
                                            case 9:
                                                bs.CesantíaenEdadAvanzadayVejezPatronal = double.Parse(val);
                                                break;
                                            case 10:
                                                bs.CesantíaenEdadAvanzadayVejezObrero = double.Parse(val);
                                                break;
                                            case 11:
                                                bs.SubtotalRCV = double.Parse(val);
                                                break;
                                            case 12:
                                                bs.AportaciónPatronal = double.Parse(val);
                                                break;
                                            case 13:
                                                bs.TipodeDescuento = val;
                                                break;
                                            case 14:
                                                bs.ValordeDescuento = double.Parse(val);
                                                break;
                                            case 15:
                                                bs.NúmerodeCrédito = val;
                                                break;
                                            case 16:
                                                bs.Amortización = double.Parse(val);
                                                break;
                                            case 17:
                                                bs.SubtotalInfonavit = double.Parse(val);
                                                break;
                                            case 18:
                                                bs.Total = double.Parse(val);
                                                break;

                                        }
                                    }


                                }
                                catch (Exception ex1)
                                {
                                    emi.Errores.Add(new Entidades.Emisiones.Error(filename, nombre, pos + 1, poscampo, val, ex1));
                                }
                            }
                            if (nombre.StartsWith("Movimientos EMA"))
                            {
                                if (ms.NSS != null)
                                {
                                    ms.Archivo = filename;
                                    emi.Mensuales.Add(ms);
                                }
                            }
                            if (nombre.StartsWith("Movimientos EBA"))
                            {
                                if (bs.NSS != null)
                                {
                                    bs.Archivo = filename;
                                    emi.Bimestrales.Add(bs);
                                }
                            }
                        }


                    }
                }

            }
            catch (Exception ex)
            {
                emi.Errores.Add(new Entidades.Emisiones.Error(filename, nombre, pos + 1, poscampo, val, ex));
            }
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


        /// <summary>
        /// Convierte una cadena de texto sin decimales a un numero decimal
        /// </summary>
        /// <param name="v">Valor a convertir</param>
        /// <returns></returns>
        private decimal ConvierteMonto(string v)

        {

            if (v == "" || v.Replace("0", "") == "")
                return 0;

            try
            {

                string decimales = "";

                decimales = v.Substring(v.Length - 2, 2);

                string entero = v.Substring(0, v.Length - 2);

                string compuesto = entero + "." + decimales;
                if (decimal.TryParse(compuesto, out decimal ret))
                {
                    return ret;
                }
                else
                    return 0;

            }
            catch
            {
                throw;
            }
        }
        string CleanAttributeName(string attributeName)
        {
            // Reemplazar cualquier espacio o carácter no válido en el nombre del atributo
            return Regex.Replace(attributeName, @"[^a-zA-Z0-9_]", "_");
        }
        public void ExcelSUA(string ruta, SUA sua)
        {
            try
            {

                using (SpreadsheetDocument package = SpreadsheetDocument.Create(ruta, SpreadsheetDocumentType.Workbook))
                {
                    CreatePartsSUA(package, sua, ruta);
                }

            }
            catch (Exception ex)
            {
                //System.Windows.MessageBox.Show(ex.Message);
                
            }



        }

        public void ExcelEmision(string ruta, Emision sua)
        {

            using (SpreadsheetDocument package = SpreadsheetDocument.Create(ruta, SpreadsheetDocumentType.Workbook))
            {
                CreatePartsEmision(package, sua);
            }




        }

        // Adds child parts and generates content of the specified part.
        private void CreatePartsSUA(SpreadsheetDocument document, SUA sua, string ruta)
        {
            try
            {



                ExtendedFilePropertiesPart extendedFilePropertiesPart1 = document.AddNewPart<ExtendedFilePropertiesPart>("rId3");
                GenerateExtendedFilePropertiesPart1ContentS(extendedFilePropertiesPart1);

                WorkbookPart workbookPart1 = document.AddWorkbookPart();
                GenerateWorkbookPart1ContentS(workbookPart1, ruta);


                WorksheetPart worksheetPart1 = workbookPart1.AddNewPart<WorksheetPart>("rId1");
                DatosP(sua.Patronales, worksheetPart1);


                WorksheetPart worksheetPart2 = workbookPart1.AddNewPart<WorksheetPart>("rId2");
                DatosA(sua.Asegurados, worksheetPart2);

                WorksheetPart worksheetPart3 = workbookPart1.AddNewPart<WorksheetPart>("rId3");
                DatosM(sua.Movimientos, worksheetPart3);

                SpreadsheetPrinterSettingsPart spreadsheetPrinterSettingsPart1 = worksheetPart3.AddNewPart<SpreadsheetPrinterSettingsPart>("rId1");
                GenerateSpreadsheetPrinterSettingsPart1Content(spreadsheetPrinterSettingsPart1);


                WorksheetPart worksheetPart4 = workbookPart1.AddNewPart<WorksheetPart>("rId4");
                DatosS(sua.Subtotales, worksheetPart4);

                WorksheetPart worksheetPart5 = workbookPart1.AddNewPart<WorksheetPart>("rId5");
                DatosT(sua.Totales, worksheetPart5);
                ThemePart themePart1 = workbookPart1.AddNewPart<ThemePart>("rId6");
                GenerateThemePart1Content(themePart1);
                WorkbookStylesPart workbookStylesPart1 = workbookPart1.AddNewPart<WorkbookStylesPart>("rId7");
                GenerateWorkbookStylesPartContent(workbookStylesPart1);
            }
            catch (Exception ex)
            {
                //System.Windows.MessageBox.Show(ex.Message);
            }
        }

        // Adds child parts and generates content of the specified part.
        private void CreatePartsEmision(SpreadsheetDocument document, Emision sua)
        {
            ExtendedFilePropertiesPart extendedFilePropertiesPart1 = document.AddNewPart<ExtendedFilePropertiesPart>("rId3");
            GenerateExtendedFilePropertiesPart1ContentE(extendedFilePropertiesPart1);

            WorkbookPart workbookPart1 = document.AddWorkbookPart();
            GenerateWorkbookPart1ContentE(workbookPart1);

            WorksheetPart worksheetPart1 = workbookPart1.AddNewPart<WorksheetPart>("rId1");
            DatosB(sua.Bimestrales, worksheetPart1);

            WorkbookStylesPart workbookStylesPart1 = workbookPart1.AddNewPart<WorkbookStylesPart>("rId7");
            GenerateWorkbookStylesPartContent(workbookStylesPart1);

            WorksheetPart worksheetPart2 = workbookPart1.AddNewPart<WorksheetPart>("rId2");
            DatosMes(sua.Mensuales, worksheetPart2);


            ThemePart themePart1 = workbookPart1.AddNewPart<ThemePart>("rId6");
            GenerateThemePart1Content(themePart1);


        }
        private void GenerateThemePart1Content(ThemePart themePart1)
        {
            A.Theme theme1 = new A.Theme() { Name = "Tema de Office" };
            theme1.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");

            A.ThemeElements themeElements1 = new A.ThemeElements();

            A.ColorScheme colorScheme1 = new A.ColorScheme() { Name = "Office" };

            A.Dark1Color dark1Color1 = new A.Dark1Color();
            A.SystemColor systemColor1 = new A.SystemColor() { Val = A.SystemColorValues.WindowText, LastColor = "000000" };

            dark1Color1.Append(systemColor1);

            A.Light1Color light1Color1 = new A.Light1Color();
            A.SystemColor systemColor2 = new A.SystemColor() { Val = A.SystemColorValues.Window, LastColor = "FFFFFF" };

            light1Color1.Append(systemColor2);

            A.Dark2Color dark2Color1 = new A.Dark2Color();
            A.RgbColorModelHex rgbColorModelHex1 = new A.RgbColorModelHex() { Val = "44546A" };

            dark2Color1.Append(rgbColorModelHex1);

            A.Light2Color light2Color1 = new A.Light2Color();
            A.RgbColorModelHex rgbColorModelHex2 = new A.RgbColorModelHex() { Val = "E7E6E6" };

            light2Color1.Append(rgbColorModelHex2);

            A.Accent1Color accent1Color1 = new A.Accent1Color();
            A.RgbColorModelHex rgbColorModelHex3 = new A.RgbColorModelHex() { Val = "4472C4" };

            accent1Color1.Append(rgbColorModelHex3);

            A.Accent2Color accent2Color1 = new A.Accent2Color();
            A.RgbColorModelHex rgbColorModelHex4 = new A.RgbColorModelHex() { Val = "ED7D31" };

            accent2Color1.Append(rgbColorModelHex4);

            A.Accent3Color accent3Color1 = new A.Accent3Color();
            A.RgbColorModelHex rgbColorModelHex5 = new A.RgbColorModelHex() { Val = "A5A5A5" };

            accent3Color1.Append(rgbColorModelHex5);

            A.Accent4Color accent4Color1 = new A.Accent4Color();
            A.RgbColorModelHex rgbColorModelHex6 = new A.RgbColorModelHex() { Val = "FFC000" };

            accent4Color1.Append(rgbColorModelHex6);

            A.Accent5Color accent5Color1 = new A.Accent5Color();
            A.RgbColorModelHex rgbColorModelHex7 = new A.RgbColorModelHex() { Val = "5B9BD5" };

            accent5Color1.Append(rgbColorModelHex7);

            A.Accent6Color accent6Color1 = new A.Accent6Color();
            A.RgbColorModelHex rgbColorModelHex8 = new A.RgbColorModelHex() { Val = "70AD47" };

            accent6Color1.Append(rgbColorModelHex8);

            A.Hyperlink hyperlink1 = new A.Hyperlink();
            A.RgbColorModelHex rgbColorModelHex9 = new A.RgbColorModelHex() { Val = "0563C1" };

            hyperlink1.Append(rgbColorModelHex9);

            A.FollowedHyperlinkColor followedHyperlinkColor1 = new A.FollowedHyperlinkColor();
            A.RgbColorModelHex rgbColorModelHex10 = new A.RgbColorModelHex() { Val = "954F72" };

            followedHyperlinkColor1.Append(rgbColorModelHex10);

            colorScheme1.Append(dark1Color1);
            colorScheme1.Append(light1Color1);
            colorScheme1.Append(dark2Color1);
            colorScheme1.Append(light2Color1);
            colorScheme1.Append(accent1Color1);
            colorScheme1.Append(accent2Color1);
            colorScheme1.Append(accent3Color1);
            colorScheme1.Append(accent4Color1);
            colorScheme1.Append(accent5Color1);
            colorScheme1.Append(accent6Color1);
            colorScheme1.Append(hyperlink1);
            colorScheme1.Append(followedHyperlinkColor1);

            A.FontScheme fontScheme2 = new A.FontScheme() { Name = "Office" };

            A.MajorFont majorFont1 = new A.MajorFont();
            A.LatinFont latinFont1 = new A.LatinFont() { Typeface = "Calibri Light", Panose = "020F0302020204030204" };
            A.EastAsianFont eastAsianFont1 = new A.EastAsianFont() { Typeface = "" };
            A.ComplexScriptFont complexScriptFont1 = new A.ComplexScriptFont() { Typeface = "" };
            A.SupplementalFont supplementalFont1 = new A.SupplementalFont() { Script = "Jpan", Typeface = "游ゴシック Light" };
            A.SupplementalFont supplementalFont2 = new A.SupplementalFont() { Script = "Hang", Typeface = "맑은 고딕" };
            A.SupplementalFont supplementalFont3 = new A.SupplementalFont() { Script = "Hans", Typeface = "等线 Light" };
            A.SupplementalFont supplementalFont4 = new A.SupplementalFont() { Script = "Hant", Typeface = "新細明體" };
            A.SupplementalFont supplementalFont5 = new A.SupplementalFont() { Script = "Arab", Typeface = "Times New Roman" };
            A.SupplementalFont supplementalFont6 = new A.SupplementalFont() { Script = "Hebr", Typeface = "Times New Roman" };
            A.SupplementalFont supplementalFont7 = new A.SupplementalFont() { Script = "Thai", Typeface = "Tahoma" };
            A.SupplementalFont supplementalFont8 = new A.SupplementalFont() { Script = "Ethi", Typeface = "Nyala" };
            A.SupplementalFont supplementalFont9 = new A.SupplementalFont() { Script = "Beng", Typeface = "Vrinda" };
            A.SupplementalFont supplementalFont10 = new A.SupplementalFont() { Script = "Gujr", Typeface = "Shruti" };
            A.SupplementalFont supplementalFont11 = new A.SupplementalFont() { Script = "Khmr", Typeface = "MoolBoran" };
            A.SupplementalFont supplementalFont12 = new A.SupplementalFont() { Script = "Knda", Typeface = "Tunga" };
            A.SupplementalFont supplementalFont13 = new A.SupplementalFont() { Script = "Guru", Typeface = "Raavi" };
            A.SupplementalFont supplementalFont14 = new A.SupplementalFont() { Script = "Cans", Typeface = "Euphemia" };
            A.SupplementalFont supplementalFont15 = new A.SupplementalFont() { Script = "Cher", Typeface = "Plantagenet Cherokee" };
            A.SupplementalFont supplementalFont16 = new A.SupplementalFont() { Script = "Yiii", Typeface = "Microsoft Yi Baiti" };
            A.SupplementalFont supplementalFont17 = new A.SupplementalFont() { Script = "Tibt", Typeface = "Microsoft Himalaya" };
            A.SupplementalFont supplementalFont18 = new A.SupplementalFont() { Script = "Thaa", Typeface = "MV Boli" };
            A.SupplementalFont supplementalFont19 = new A.SupplementalFont() { Script = "Deva", Typeface = "Mangal" };
            A.SupplementalFont supplementalFont20 = new A.SupplementalFont() { Script = "Telu", Typeface = "Gautami" };
            A.SupplementalFont supplementalFont21 = new A.SupplementalFont() { Script = "Taml", Typeface = "Latha" };
            A.SupplementalFont supplementalFont22 = new A.SupplementalFont() { Script = "Syrc", Typeface = "Estrangelo Edessa" };
            A.SupplementalFont supplementalFont23 = new A.SupplementalFont() { Script = "Orya", Typeface = "Kalinga" };
            A.SupplementalFont supplementalFont24 = new A.SupplementalFont() { Script = "Mlym", Typeface = "Kartika" };
            A.SupplementalFont supplementalFont25 = new A.SupplementalFont() { Script = "Laoo", Typeface = "DokChampa" };
            A.SupplementalFont supplementalFont26 = new A.SupplementalFont() { Script = "Sinh", Typeface = "Iskoola Pota" };
            A.SupplementalFont supplementalFont27 = new A.SupplementalFont() { Script = "Mong", Typeface = "Mongolian Baiti" };
            A.SupplementalFont supplementalFont28 = new A.SupplementalFont() { Script = "Viet", Typeface = "Times New Roman" };
            A.SupplementalFont supplementalFont29 = new A.SupplementalFont() { Script = "Uigh", Typeface = "Microsoft Uighur" };
            A.SupplementalFont supplementalFont30 = new A.SupplementalFont() { Script = "Geor", Typeface = "Sylfaen" };
            A.SupplementalFont supplementalFont31 = new A.SupplementalFont() { Script = "Armn", Typeface = "Arial" };
            A.SupplementalFont supplementalFont32 = new A.SupplementalFont() { Script = "Bugi", Typeface = "Leelawadee UI" };
            A.SupplementalFont supplementalFont33 = new A.SupplementalFont() { Script = "Bopo", Typeface = "Microsoft JhengHei" };
            A.SupplementalFont supplementalFont34 = new A.SupplementalFont() { Script = "Java", Typeface = "Javanese Text" };
            A.SupplementalFont supplementalFont35 = new A.SupplementalFont() { Script = "Lisu", Typeface = "Segoe UI" };
            A.SupplementalFont supplementalFont36 = new A.SupplementalFont() { Script = "Mymr", Typeface = "Myanmar Text" };
            A.SupplementalFont supplementalFont37 = new A.SupplementalFont() { Script = "Nkoo", Typeface = "Ebrima" };
            A.SupplementalFont supplementalFont38 = new A.SupplementalFont() { Script = "Olck", Typeface = "Nirmala UI" };
            A.SupplementalFont supplementalFont39 = new A.SupplementalFont() { Script = "Osma", Typeface = "Ebrima" };
            A.SupplementalFont supplementalFont40 = new A.SupplementalFont() { Script = "Phag", Typeface = "Phagspa" };
            A.SupplementalFont supplementalFont41 = new A.SupplementalFont() { Script = "Syrn", Typeface = "Estrangelo Edessa" };
            A.SupplementalFont supplementalFont42 = new A.SupplementalFont() { Script = "Syrj", Typeface = "Estrangelo Edessa" };
            A.SupplementalFont supplementalFont43 = new A.SupplementalFont() { Script = "Syre", Typeface = "Estrangelo Edessa" };
            A.SupplementalFont supplementalFont44 = new A.SupplementalFont() { Script = "Sora", Typeface = "Nirmala UI" };
            A.SupplementalFont supplementalFont45 = new A.SupplementalFont() { Script = "Tale", Typeface = "Microsoft Tai Le" };
            A.SupplementalFont supplementalFont46 = new A.SupplementalFont() { Script = "Talu", Typeface = "Microsoft New Tai Lue" };
            A.SupplementalFont supplementalFont47 = new A.SupplementalFont() { Script = "Tfng", Typeface = "Ebrima" };

            majorFont1.Append(latinFont1);
            majorFont1.Append(eastAsianFont1);
            majorFont1.Append(complexScriptFont1);
            majorFont1.Append(supplementalFont1);
            majorFont1.Append(supplementalFont2);
            majorFont1.Append(supplementalFont3);
            majorFont1.Append(supplementalFont4);
            majorFont1.Append(supplementalFont5);
            majorFont1.Append(supplementalFont6);
            majorFont1.Append(supplementalFont7);
            majorFont1.Append(supplementalFont8);
            majorFont1.Append(supplementalFont9);
            majorFont1.Append(supplementalFont10);
            majorFont1.Append(supplementalFont11);
            majorFont1.Append(supplementalFont12);
            majorFont1.Append(supplementalFont13);
            majorFont1.Append(supplementalFont14);
            majorFont1.Append(supplementalFont15);
            majorFont1.Append(supplementalFont16);
            majorFont1.Append(supplementalFont17);
            majorFont1.Append(supplementalFont18);
            majorFont1.Append(supplementalFont19);
            majorFont1.Append(supplementalFont20);
            majorFont1.Append(supplementalFont21);
            majorFont1.Append(supplementalFont22);
            majorFont1.Append(supplementalFont23);
            majorFont1.Append(supplementalFont24);
            majorFont1.Append(supplementalFont25);
            majorFont1.Append(supplementalFont26);
            majorFont1.Append(supplementalFont27);
            majorFont1.Append(supplementalFont28);
            majorFont1.Append(supplementalFont29);
            majorFont1.Append(supplementalFont30);
            majorFont1.Append(supplementalFont31);
            majorFont1.Append(supplementalFont32);
            majorFont1.Append(supplementalFont33);
            majorFont1.Append(supplementalFont34);
            majorFont1.Append(supplementalFont35);
            majorFont1.Append(supplementalFont36);
            majorFont1.Append(supplementalFont37);
            majorFont1.Append(supplementalFont38);
            majorFont1.Append(supplementalFont39);
            majorFont1.Append(supplementalFont40);
            majorFont1.Append(supplementalFont41);
            majorFont1.Append(supplementalFont42);
            majorFont1.Append(supplementalFont43);
            majorFont1.Append(supplementalFont44);
            majorFont1.Append(supplementalFont45);
            majorFont1.Append(supplementalFont46);
            majorFont1.Append(supplementalFont47);

            A.MinorFont minorFont1 = new A.MinorFont();
            A.LatinFont latinFont2 = new A.LatinFont() { Typeface = "Calibri", Panose = "020F0502020204030204" };
            A.EastAsianFont eastAsianFont2 = new A.EastAsianFont() { Typeface = "" };
            A.ComplexScriptFont complexScriptFont2 = new A.ComplexScriptFont() { Typeface = "" };
            A.SupplementalFont supplementalFont48 = new A.SupplementalFont() { Script = "Jpan", Typeface = "游ゴシック" };
            A.SupplementalFont supplementalFont49 = new A.SupplementalFont() { Script = "Hang", Typeface = "맑은 고딕" };
            A.SupplementalFont supplementalFont50 = new A.SupplementalFont() { Script = "Hans", Typeface = "等线" };
            A.SupplementalFont supplementalFont51 = new A.SupplementalFont() { Script = "Hant", Typeface = "新細明體" };
            A.SupplementalFont supplementalFont52 = new A.SupplementalFont() { Script = "Arab", Typeface = "Arial" };
            A.SupplementalFont supplementalFont53 = new A.SupplementalFont() { Script = "Hebr", Typeface = "Arial" };
            A.SupplementalFont supplementalFont54 = new A.SupplementalFont() { Script = "Thai", Typeface = "Tahoma" };
            A.SupplementalFont supplementalFont55 = new A.SupplementalFont() { Script = "Ethi", Typeface = "Nyala" };
            A.SupplementalFont supplementalFont56 = new A.SupplementalFont() { Script = "Beng", Typeface = "Vrinda" };
            A.SupplementalFont supplementalFont57 = new A.SupplementalFont() { Script = "Gujr", Typeface = "Shruti" };
            A.SupplementalFont supplementalFont58 = new A.SupplementalFont() { Script = "Khmr", Typeface = "DaunPenh" };
            A.SupplementalFont supplementalFont59 = new A.SupplementalFont() { Script = "Knda", Typeface = "Tunga" };
            A.SupplementalFont supplementalFont60 = new A.SupplementalFont() { Script = "Guru", Typeface = "Raavi" };
            A.SupplementalFont supplementalFont61 = new A.SupplementalFont() { Script = "Cans", Typeface = "Euphemia" };
            A.SupplementalFont supplementalFont62 = new A.SupplementalFont() { Script = "Cher", Typeface = "Plantagenet Cherokee" };
            A.SupplementalFont supplementalFont63 = new A.SupplementalFont() { Script = "Yiii", Typeface = "Microsoft Yi Baiti" };
            A.SupplementalFont supplementalFont64 = new A.SupplementalFont() { Script = "Tibt", Typeface = "Microsoft Himalaya" };
            A.SupplementalFont supplementalFont65 = new A.SupplementalFont() { Script = "Thaa", Typeface = "MV Boli" };
            A.SupplementalFont supplementalFont66 = new A.SupplementalFont() { Script = "Deva", Typeface = "Mangal" };
            A.SupplementalFont supplementalFont67 = new A.SupplementalFont() { Script = "Telu", Typeface = "Gautami" };
            A.SupplementalFont supplementalFont68 = new A.SupplementalFont() { Script = "Taml", Typeface = "Latha" };
            A.SupplementalFont supplementalFont69 = new A.SupplementalFont() { Script = "Syrc", Typeface = "Estrangelo Edessa" };
            A.SupplementalFont supplementalFont70 = new A.SupplementalFont() { Script = "Orya", Typeface = "Kalinga" };
            A.SupplementalFont supplementalFont71 = new A.SupplementalFont() { Script = "Mlym", Typeface = "Kartika" };
            A.SupplementalFont supplementalFont72 = new A.SupplementalFont() { Script = "Laoo", Typeface = "DokChampa" };
            A.SupplementalFont supplementalFont73 = new A.SupplementalFont() { Script = "Sinh", Typeface = "Iskoola Pota" };
            A.SupplementalFont supplementalFont74 = new A.SupplementalFont() { Script = "Mong", Typeface = "Mongolian Baiti" };
            A.SupplementalFont supplementalFont75 = new A.SupplementalFont() { Script = "Viet", Typeface = "Arial" };
            A.SupplementalFont supplementalFont76 = new A.SupplementalFont() { Script = "Uigh", Typeface = "Microsoft Uighur" };
            A.SupplementalFont supplementalFont77 = new A.SupplementalFont() { Script = "Geor", Typeface = "Sylfaen" };
            A.SupplementalFont supplementalFont78 = new A.SupplementalFont() { Script = "Armn", Typeface = "Arial" };
            A.SupplementalFont supplementalFont79 = new A.SupplementalFont() { Script = "Bugi", Typeface = "Leelawadee UI" };
            A.SupplementalFont supplementalFont80 = new A.SupplementalFont() { Script = "Bopo", Typeface = "Microsoft JhengHei" };
            A.SupplementalFont supplementalFont81 = new A.SupplementalFont() { Script = "Java", Typeface = "Javanese Text" };
            A.SupplementalFont supplementalFont82 = new A.SupplementalFont() { Script = "Lisu", Typeface = "Segoe UI" };
            A.SupplementalFont supplementalFont83 = new A.SupplementalFont() { Script = "Mymr", Typeface = "Myanmar Text" };
            A.SupplementalFont supplementalFont84 = new A.SupplementalFont() { Script = "Nkoo", Typeface = "Ebrima" };
            A.SupplementalFont supplementalFont85 = new A.SupplementalFont() { Script = "Olck", Typeface = "Nirmala UI" };
            A.SupplementalFont supplementalFont86 = new A.SupplementalFont() { Script = "Osma", Typeface = "Ebrima" };
            A.SupplementalFont supplementalFont87 = new A.SupplementalFont() { Script = "Phag", Typeface = "Phagspa" };
            A.SupplementalFont supplementalFont88 = new A.SupplementalFont() { Script = "Syrn", Typeface = "Estrangelo Edessa" };
            A.SupplementalFont supplementalFont89 = new A.SupplementalFont() { Script = "Syrj", Typeface = "Estrangelo Edessa" };
            A.SupplementalFont supplementalFont90 = new A.SupplementalFont() { Script = "Syre", Typeface = "Estrangelo Edessa" };
            A.SupplementalFont supplementalFont91 = new A.SupplementalFont() { Script = "Sora", Typeface = "Nirmala UI" };
            A.SupplementalFont supplementalFont92 = new A.SupplementalFont() { Script = "Tale", Typeface = "Microsoft Tai Le" };
            A.SupplementalFont supplementalFont93 = new A.SupplementalFont() { Script = "Talu", Typeface = "Microsoft New Tai Lue" };
            A.SupplementalFont supplementalFont94 = new A.SupplementalFont() { Script = "Tfng", Typeface = "Ebrima" };

            minorFont1.Append(latinFont2);
            minorFont1.Append(eastAsianFont2);
            minorFont1.Append(complexScriptFont2);
            minorFont1.Append(supplementalFont48);
            minorFont1.Append(supplementalFont49);
            minorFont1.Append(supplementalFont50);
            minorFont1.Append(supplementalFont51);
            minorFont1.Append(supplementalFont52);
            minorFont1.Append(supplementalFont53);
            minorFont1.Append(supplementalFont54);
            minorFont1.Append(supplementalFont55);
            minorFont1.Append(supplementalFont56);
            minorFont1.Append(supplementalFont57);
            minorFont1.Append(supplementalFont58);
            minorFont1.Append(supplementalFont59);
            minorFont1.Append(supplementalFont60);
            minorFont1.Append(supplementalFont61);
            minorFont1.Append(supplementalFont62);
            minorFont1.Append(supplementalFont63);
            minorFont1.Append(supplementalFont64);
            minorFont1.Append(supplementalFont65);
            minorFont1.Append(supplementalFont66);
            minorFont1.Append(supplementalFont67);
            minorFont1.Append(supplementalFont68);
            minorFont1.Append(supplementalFont69);
            minorFont1.Append(supplementalFont70);
            minorFont1.Append(supplementalFont71);
            minorFont1.Append(supplementalFont72);
            minorFont1.Append(supplementalFont73);
            minorFont1.Append(supplementalFont74);
            minorFont1.Append(supplementalFont75);
            minorFont1.Append(supplementalFont76);
            minorFont1.Append(supplementalFont77);
            minorFont1.Append(supplementalFont78);
            minorFont1.Append(supplementalFont79);
            minorFont1.Append(supplementalFont80);
            minorFont1.Append(supplementalFont81);
            minorFont1.Append(supplementalFont82);
            minorFont1.Append(supplementalFont83);
            minorFont1.Append(supplementalFont84);
            minorFont1.Append(supplementalFont85);
            minorFont1.Append(supplementalFont86);
            minorFont1.Append(supplementalFont87);
            minorFont1.Append(supplementalFont88);
            minorFont1.Append(supplementalFont89);
            minorFont1.Append(supplementalFont90);
            minorFont1.Append(supplementalFont91);
            minorFont1.Append(supplementalFont92);
            minorFont1.Append(supplementalFont93);
            minorFont1.Append(supplementalFont94);

            fontScheme2.Append(majorFont1);
            fontScheme2.Append(minorFont1);

            A.FormatScheme formatScheme1 = new A.FormatScheme() { Name = "Office" };

            A.FillStyleList fillStyleList1 = new A.FillStyleList();

            A.SolidFill solidFill1 = new A.SolidFill();
            A.SchemeColor schemeColor1 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };

            solidFill1.Append(schemeColor1);

            A.GradientFill gradientFill1 = new A.GradientFill() { RotateWithShape = true };

            A.GradientStopList gradientStopList1 = new A.GradientStopList();

            A.GradientStop gradientStop1 = new A.GradientStop() { Position = 0 };

            A.SchemeColor schemeColor2 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.LuminanceModulation luminanceModulation1 = new A.LuminanceModulation() { Val = 110000 };
            A.SaturationModulation saturationModulation1 = new A.SaturationModulation() { Val = 105000 };
            A.Tint tint1 = new A.Tint() { Val = 67000 };

            schemeColor2.Append(luminanceModulation1);
            schemeColor2.Append(saturationModulation1);
            schemeColor2.Append(tint1);

            gradientStop1.Append(schemeColor2);

            A.GradientStop gradientStop2 = new A.GradientStop() { Position = 50000 };

            A.SchemeColor schemeColor3 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.LuminanceModulation luminanceModulation2 = new A.LuminanceModulation() { Val = 105000 };
            A.SaturationModulation saturationModulation2 = new A.SaturationModulation() { Val = 103000 };
            A.Tint tint2 = new A.Tint() { Val = 73000 };

            schemeColor3.Append(luminanceModulation2);
            schemeColor3.Append(saturationModulation2);
            schemeColor3.Append(tint2);

            gradientStop2.Append(schemeColor3);

            A.GradientStop gradientStop3 = new A.GradientStop() { Position = 100000 };

            A.SchemeColor schemeColor4 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.LuminanceModulation luminanceModulation3 = new A.LuminanceModulation() { Val = 105000 };
            A.SaturationModulation saturationModulation3 = new A.SaturationModulation() { Val = 109000 };
            A.Tint tint3 = new A.Tint() { Val = 81000 };

            schemeColor4.Append(luminanceModulation3);
            schemeColor4.Append(saturationModulation3);
            schemeColor4.Append(tint3);

            gradientStop3.Append(schemeColor4);

            gradientStopList1.Append(gradientStop1);
            gradientStopList1.Append(gradientStop2);
            gradientStopList1.Append(gradientStop3);
            A.LinearGradientFill linearGradientFill1 = new A.LinearGradientFill() { Angle = 5400000, Scaled = false };

            gradientFill1.Append(gradientStopList1);
            gradientFill1.Append(linearGradientFill1);

            A.GradientFill gradientFill2 = new A.GradientFill() { RotateWithShape = true };

            A.GradientStopList gradientStopList2 = new A.GradientStopList();

            A.GradientStop gradientStop4 = new A.GradientStop() { Position = 0 };

            A.SchemeColor schemeColor5 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.SaturationModulation saturationModulation4 = new A.SaturationModulation() { Val = 103000 };
            A.LuminanceModulation luminanceModulation4 = new A.LuminanceModulation() { Val = 102000 };
            A.Tint tint4 = new A.Tint() { Val = 94000 };

            schemeColor5.Append(saturationModulation4);
            schemeColor5.Append(luminanceModulation4);
            schemeColor5.Append(tint4);

            gradientStop4.Append(schemeColor5);

            A.GradientStop gradientStop5 = new A.GradientStop() { Position = 50000 };

            A.SchemeColor schemeColor6 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.SaturationModulation saturationModulation5 = new A.SaturationModulation() { Val = 110000 };
            A.LuminanceModulation luminanceModulation5 = new A.LuminanceModulation() { Val = 100000 };
            A.Shade shade1 = new A.Shade() { Val = 100000 };

            schemeColor6.Append(saturationModulation5);
            schemeColor6.Append(luminanceModulation5);
            schemeColor6.Append(shade1);

            gradientStop5.Append(schemeColor6);

            A.GradientStop gradientStop6 = new A.GradientStop() { Position = 100000 };

            A.SchemeColor schemeColor7 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.LuminanceModulation luminanceModulation6 = new A.LuminanceModulation() { Val = 99000 };
            A.SaturationModulation saturationModulation6 = new A.SaturationModulation() { Val = 120000 };
            A.Shade shade2 = new A.Shade() { Val = 78000 };

            schemeColor7.Append(luminanceModulation6);
            schemeColor7.Append(saturationModulation6);
            schemeColor7.Append(shade2);

            gradientStop6.Append(schemeColor7);

            gradientStopList2.Append(gradientStop4);
            gradientStopList2.Append(gradientStop5);
            gradientStopList2.Append(gradientStop6);
            A.LinearGradientFill linearGradientFill2 = new A.LinearGradientFill() { Angle = 5400000, Scaled = false };

            gradientFill2.Append(gradientStopList2);
            gradientFill2.Append(linearGradientFill2);

            fillStyleList1.Append(solidFill1);
            fillStyleList1.Append(gradientFill1);
            fillStyleList1.Append(gradientFill2);

            A.LineStyleList lineStyleList1 = new A.LineStyleList();

            A.Outline outline1 = new A.Outline() { Width = 6350, CapType = A.LineCapValues.Flat, CompoundLineType = A.CompoundLineValues.Single, Alignment = A.PenAlignmentValues.Center };

            A.SolidFill solidFill2 = new A.SolidFill();
            A.SchemeColor schemeColor8 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };

            solidFill2.Append(schemeColor8);
            A.PresetDash presetDash1 = new A.PresetDash() { Val = A.PresetLineDashValues.Solid };
            A.Miter miter1 = new A.Miter() { Limit = 800000 };

            outline1.Append(solidFill2);
            outline1.Append(presetDash1);
            outline1.Append(miter1);

            A.Outline outline2 = new A.Outline() { Width = 12700, CapType = A.LineCapValues.Flat, CompoundLineType = A.CompoundLineValues.Single, Alignment = A.PenAlignmentValues.Center };

            A.SolidFill solidFill3 = new A.SolidFill();
            A.SchemeColor schemeColor9 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };

            solidFill3.Append(schemeColor9);
            A.PresetDash presetDash2 = new A.PresetDash() { Val = A.PresetLineDashValues.Solid };
            A.Miter miter2 = new A.Miter() { Limit = 800000 };

            outline2.Append(solidFill3);
            outline2.Append(presetDash2);
            outline2.Append(miter2);

            A.Outline outline3 = new A.Outline() { Width = 19050, CapType = A.LineCapValues.Flat, CompoundLineType = A.CompoundLineValues.Single, Alignment = A.PenAlignmentValues.Center };

            A.SolidFill solidFill4 = new A.SolidFill();
            A.SchemeColor schemeColor10 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };

            solidFill4.Append(schemeColor10);
            A.PresetDash presetDash3 = new A.PresetDash() { Val = A.PresetLineDashValues.Solid };
            A.Miter miter3 = new A.Miter() { Limit = 800000 };

            outline3.Append(solidFill4);
            outline3.Append(presetDash3);
            outline3.Append(miter3);

            lineStyleList1.Append(outline1);
            lineStyleList1.Append(outline2);
            lineStyleList1.Append(outline3);

            A.EffectStyleList effectStyleList1 = new A.EffectStyleList();

            A.EffectStyle effectStyle1 = new A.EffectStyle();
            A.EffectList effectList1 = new A.EffectList();

            effectStyle1.Append(effectList1);

            A.EffectStyle effectStyle2 = new A.EffectStyle();
            A.EffectList effectList2 = new A.EffectList();

            effectStyle2.Append(effectList2);

            A.EffectStyle effectStyle3 = new A.EffectStyle();

            A.EffectList effectList3 = new A.EffectList();

            A.OuterShadow outerShadow1 = new A.OuterShadow() { BlurRadius = 57150L, Distance = 19050L, Direction = 5400000, Alignment = A.RectangleAlignmentValues.Center, RotateWithShape = false };

            A.RgbColorModelHex rgbColorModelHex11 = new A.RgbColorModelHex() { Val = "000000" };
            A.Alpha alpha1 = new A.Alpha() { Val = 63000 };

            rgbColorModelHex11.Append(alpha1);

            outerShadow1.Append(rgbColorModelHex11);

            effectList3.Append(outerShadow1);

            effectStyle3.Append(effectList3);

            effectStyleList1.Append(effectStyle1);
            effectStyleList1.Append(effectStyle2);
            effectStyleList1.Append(effectStyle3);

            A.BackgroundFillStyleList backgroundFillStyleList1 = new A.BackgroundFillStyleList();

            A.SolidFill solidFill5 = new A.SolidFill();
            A.SchemeColor schemeColor11 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };

            solidFill5.Append(schemeColor11);

            A.SolidFill solidFill6 = new A.SolidFill();

            A.SchemeColor schemeColor12 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.Tint tint5 = new A.Tint() { Val = 95000 };
            A.SaturationModulation saturationModulation7 = new A.SaturationModulation() { Val = 170000 };

            schemeColor12.Append(tint5);
            schemeColor12.Append(saturationModulation7);

            solidFill6.Append(schemeColor12);

            A.GradientFill gradientFill3 = new A.GradientFill() { RotateWithShape = true };

            A.GradientStopList gradientStopList3 = new A.GradientStopList();

            A.GradientStop gradientStop7 = new A.GradientStop() { Position = 0 };

            A.SchemeColor schemeColor13 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.Tint tint6 = new A.Tint() { Val = 93000 };
            A.SaturationModulation saturationModulation8 = new A.SaturationModulation() { Val = 150000 };
            A.Shade shade3 = new A.Shade() { Val = 98000 };
            A.LuminanceModulation luminanceModulation7 = new A.LuminanceModulation() { Val = 102000 };

            schemeColor13.Append(tint6);
            schemeColor13.Append(saturationModulation8);
            schemeColor13.Append(shade3);
            schemeColor13.Append(luminanceModulation7);

            gradientStop7.Append(schemeColor13);

            A.GradientStop gradientStop8 = new A.GradientStop() { Position = 50000 };

            A.SchemeColor schemeColor14 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.Tint tint7 = new A.Tint() { Val = 98000 };
            A.SaturationModulation saturationModulation9 = new A.SaturationModulation() { Val = 130000 };
            A.Shade shade4 = new A.Shade() { Val = 90000 };
            A.LuminanceModulation luminanceModulation8 = new A.LuminanceModulation() { Val = 103000 };

            schemeColor14.Append(tint7);
            schemeColor14.Append(saturationModulation9);
            schemeColor14.Append(shade4);
            schemeColor14.Append(luminanceModulation8);

            gradientStop8.Append(schemeColor14);

            A.GradientStop gradientStop9 = new A.GradientStop() { Position = 100000 };

            A.SchemeColor schemeColor15 = new A.SchemeColor() { Val = A.SchemeColorValues.PhColor };
            A.Shade shade5 = new A.Shade() { Val = 63000 };
            A.SaturationModulation saturationModulation10 = new A.SaturationModulation() { Val = 120000 };

            schemeColor15.Append(shade5);
            schemeColor15.Append(saturationModulation10);

            gradientStop9.Append(schemeColor15);

            gradientStopList3.Append(gradientStop7);
            gradientStopList3.Append(gradientStop8);
            gradientStopList3.Append(gradientStop9);
            A.LinearGradientFill linearGradientFill3 = new A.LinearGradientFill() { Angle = 5400000, Scaled = false };

            gradientFill3.Append(gradientStopList3);
            gradientFill3.Append(linearGradientFill3);

            backgroundFillStyleList1.Append(solidFill5);
            backgroundFillStyleList1.Append(solidFill6);
            backgroundFillStyleList1.Append(gradientFill3);

            formatScheme1.Append(fillStyleList1);
            formatScheme1.Append(lineStyleList1);
            formatScheme1.Append(effectStyleList1);
            formatScheme1.Append(backgroundFillStyleList1);

            themeElements1.Append(colorScheme1);
            themeElements1.Append(fontScheme2);
            themeElements1.Append(formatScheme1);
            A.ObjectDefaults objectDefaults1 = new A.ObjectDefaults();
            A.ExtraColorSchemeList extraColorSchemeList1 = new A.ExtraColorSchemeList();

            A.OfficeStyleSheetExtensionList officeStyleSheetExtensionList1 = new A.OfficeStyleSheetExtensionList();

            A.OfficeStyleSheetExtension officeStyleSheetExtension1 = new A.OfficeStyleSheetExtension() { Uri = "{05A4C25C-085E-4340-85A3-A5531E510DB2}" };

            Thm15.ThemeFamily themeFamily1 = new Thm15.ThemeFamily() { Name = "Office Theme", Id = "{62F939B6-93AF-4DB8-9C6B-D6C7DFDC589F}", Vid = "{4A3C46E8-61CC-4603-A589-7422A47A8E4A}" };
            themeFamily1.AddNamespaceDeclaration("thm15", "http://schemas.microsoft.com/office/thememl/2012/main");

            officeStyleSheetExtension1.Append(themeFamily1);

            officeStyleSheetExtensionList1.Append(officeStyleSheetExtension1);

            theme1.Append(themeElements1);
            theme1.Append(objectDefaults1);
            theme1.Append(extraColorSchemeList1);
            theme1.Append(officeStyleSheetExtensionList1);

            themePart1.Theme = theme1;
        }
        private System.IO.Stream GetBinaryDataStream(string base64String)
        {
            return new System.IO.MemoryStream(System.Convert.FromBase64String(base64String));
        }
        private string spreadsheetPrinterSettingsPart1Data = "QwBhAG4AbwBuACAAVABTADMAMwAwADAAIABzAGUAcgBpAGUAcwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEECgzcANQOA9+BAwEAAQDqCm8IZAABAAcA/f8CAAEAAAABAAEAQwBhAHIAdABhAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAgAAAAEAAAABAAAAAAAAAAAAAAAAAAAAAAAAANQOAABCSkRNCgwAAAAAAACQCgAA2QAAANkAAAAAAAAAAAAAAAEAAABWVAAAJG0AACwBAACAAgAAYE8AAARqAAAsAQAAgAIAAGBPAAAEagAAVlQAACRtAAAsAQAAgAIAAHYCAAD0AQAAYE8AAARqAAAsAQAAgAIAAHYCAAD0AQAALAEAAIACAAB2AgAA9AEAAGBPAAAEagAAWAJYAhgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAnAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAIAAAADAAAAAwAAAAAAAAACAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAIAAwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAEAAAADAAAAAwAAAAIAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAEAAAADAAAABwAAAAMAAAAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAwAAAAIAAAABAAAAAAAAAAEAAAAAAAAAAAAAAGQAAAABAAAAVlQAACRtAAAAAAAAAQAAAFZUAAAkbQAAAAAAAAIAAAAAAAAAAQAAAAEAAAABAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAJMAAAAAAAAAAAAAAEAKAAABAAAAAQAAADQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEAAAD//wAAAAAAAAAAAAAAAAAACgAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAAAAAAAAAAAAAAAAAAAAAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAAAAAP//AAAAAAAAAAAAAAAAAAACAAAAAAAAAAAAAAAAAAAAAQAAAAAAAAABAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABWVAAAJG0AAAAAAAABAAAAfwAAAH8AAAB/AAAAfwAAAAAAAAAAAAAAAAAAAAAAAADnAwAA/wAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAAAAAAAAAAAKAAAAAAAAAAAAAAAAAAAAAAAAAOcDAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAUAAAABAAAAAAAAAAIAAAAAAAAAAgAAAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAOgDAAAAAAAAAQAAAAAAAAABAAAAAAAAAAAAAAACAAAAAAAAAAAAAAAAAAAAAQAAAAAAAAAEAAAAAAAAAAAAAAABAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAQAAAAEAAAAAAAAAAAAAAAAAAAAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAEAAAAZAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAQwBhAG4AbwBuACAAVABTADMAMwAwADAAIABzAGUAcgBpAGUAcwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEECgzcANQOA9+BAwEAAQDqCm8IZAABAAcA/f8CAAEAAAABAAEAQwBhAHIAdABhAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAgAAAAEAAAABAAAAAAAAAAAAAAAAAAAAAAAAAPEyeso=";


        // Generates content of spreadsheetPrinterSettingsPart1.
        private void GenerateSpreadsheetPrinterSettingsPart1Content(SpreadsheetPrinterSettingsPart spreadsheetPrinterSettingsPart1)
        {
            System.IO.Stream data = GetBinaryDataStream(spreadsheetPrinterSettingsPart1Data);
            spreadsheetPrinterSettingsPart1.FeedData(data);
            data.Close();
        }


        // Generates content of extendedFilePropertiesPart1.
        private void GenerateExtendedFilePropertiesPart1ContentS(ExtendedFilePropertiesPart extendedFilePropertiesPart1)
        {
            Ap.Properties properties1 = new Ap.Properties();
            properties1.AddNamespaceDeclaration("vt", "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes");
            Ap.Application application1 = new Ap.Application();
            application1.Text = "Microsoft Excel";
            Ap.DocumentSecurity documentSecurity1 = new Ap.DocumentSecurity();
            documentSecurity1.Text = "0";
            Ap.ScaleCrop scaleCrop1 = new Ap.ScaleCrop();
            scaleCrop1.Text = "false";

            Ap.HeadingPairs headingPairs1 = new Ap.HeadingPairs();

            Vt.VTVector vTVector1 = new Vt.VTVector() { BaseType = Vt.VectorBaseValues.Variant, Size = (UInt32Value)2U };

            Vt.Variant variant1 = new Vt.Variant();
            Vt.VTLPSTR vTLPSTR1 = new Vt.VTLPSTR();
            vTLPSTR1.Text = "Hojas de cálculo";

            variant1.Append(vTLPSTR1);

            Vt.Variant variant2 = new Vt.Variant();
            Vt.VTInt32 vTInt321 = new Vt.VTInt32();
            vTInt321.Text = "5";

            variant2.Append(vTInt321);

            vTVector1.Append(variant1);
            vTVector1.Append(variant2);

            headingPairs1.Append(vTVector1);

            Ap.TitlesOfParts titlesOfParts1 = new Ap.TitlesOfParts();

            Vt.VTVector vTVector2 = new Vt.VTVector() { BaseType = Vt.VectorBaseValues.Lpstr, Size = (UInt32Value)5U };
            Vt.VTLPSTR vTLPSTR2 = new Vt.VTLPSTR();
            vTLPSTR2.Text = "Patronal";
            Vt.VTLPSTR vTLPSTR3 = new Vt.VTLPSTR();
            vTLPSTR3.Text = "Asegurados";
            Vt.VTLPSTR vTLPSTR4 = new Vt.VTLPSTR();
            vTLPSTR4.Text = "Movimientos";
            Vt.VTLPSTR vTLPSTR5 = new Vt.VTLPSTR();
            vTLPSTR5.Text = "Subtotales";
            Vt.VTLPSTR vTLPSTR6 = new Vt.VTLPSTR();
            vTLPSTR6.Text = "Totales";

            vTVector2.Append(vTLPSTR2);
            vTVector2.Append(vTLPSTR3);
            vTVector2.Append(vTLPSTR4);
            vTVector2.Append(vTLPSTR5);
            vTVector2.Append(vTLPSTR6);

            titlesOfParts1.Append(vTVector2);
            Ap.Company company1 = new Ap.Company();
            company1.Text = "";
            Ap.LinksUpToDate linksUpToDate1 = new Ap.LinksUpToDate();
            linksUpToDate1.Text = "false";
            Ap.SharedDocument sharedDocument1 = new Ap.SharedDocument();
            sharedDocument1.Text = "false";
            Ap.HyperlinksChanged hyperlinksChanged1 = new Ap.HyperlinksChanged();
            hyperlinksChanged1.Text = "false";
            Ap.ApplicationVersion applicationVersion1 = new Ap.ApplicationVersion();
            applicationVersion1.Text = "16.0300";

            properties1.Append(application1);
            properties1.Append(documentSecurity1);
            properties1.Append(scaleCrop1);
            properties1.Append(headingPairs1);
            properties1.Append(titlesOfParts1);
            properties1.Append(company1);
            properties1.Append(linksUpToDate1);
            properties1.Append(sharedDocument1);
            properties1.Append(hyperlinksChanged1);
            properties1.Append(applicationVersion1);

            extendedFilePropertiesPart1.Properties = properties1;
        }
        private void GenerateExtendedFilePropertiesPart1ContentE(ExtendedFilePropertiesPart extendedFilePropertiesPart1)
        {
            Ap.Properties properties1 = new Ap.Properties();
            properties1.AddNamespaceDeclaration("vt", "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes");
            Ap.Application application1 = new Ap.Application();
            application1.Text = "Microsoft Excel";
            Ap.DocumentSecurity documentSecurity1 = new Ap.DocumentSecurity();
            documentSecurity1.Text = "0";
            Ap.ScaleCrop scaleCrop1 = new Ap.ScaleCrop();
            scaleCrop1.Text = "false";

            Ap.HeadingPairs headingPairs1 = new Ap.HeadingPairs();

            Vt.VTVector vTVector1 = new Vt.VTVector() { BaseType = Vt.VectorBaseValues.Variant, Size = (UInt32Value)2U };

            Vt.Variant variant1 = new Vt.Variant();
            Vt.VTLPSTR vTLPSTR1 = new Vt.VTLPSTR();
            vTLPSTR1.Text = "Hojas de cálculo";

            variant1.Append(vTLPSTR1);

            Vt.Variant variant2 = new Vt.Variant();
            Vt.VTInt32 vTInt321 = new Vt.VTInt32();
            vTInt321.Text = "5";

            variant2.Append(vTInt321);

            vTVector1.Append(variant1);
            vTVector1.Append(variant2);

            headingPairs1.Append(vTVector1);

            Ap.TitlesOfParts titlesOfParts1 = new Ap.TitlesOfParts();

            Vt.VTVector vTVector2 = new Vt.VTVector() { BaseType = Vt.VectorBaseValues.Lpstr, Size = (UInt32Value)5U };
            Vt.VTLPSTR vTLPSTR2 = new Vt.VTLPSTR();
            vTLPSTR2.Text = "Bimestral";
            Vt.VTLPSTR vTLPSTR3 = new Vt.VTLPSTR();
            vTLPSTR3.Text = "Mensual";


            vTVector2.Append(vTLPSTR2);
            vTVector2.Append(vTLPSTR3);

            titlesOfParts1.Append(vTVector2);
            Ap.Company company1 = new Ap.Company();
            company1.Text = "";
            Ap.LinksUpToDate linksUpToDate1 = new Ap.LinksUpToDate();
            linksUpToDate1.Text = "false";
            Ap.SharedDocument sharedDocument1 = new Ap.SharedDocument();
            sharedDocument1.Text = "false";
            Ap.HyperlinksChanged hyperlinksChanged1 = new Ap.HyperlinksChanged();
            hyperlinksChanged1.Text = "false";
            Ap.ApplicationVersion applicationVersion1 = new Ap.ApplicationVersion();
            applicationVersion1.Text = "16.0300";

            properties1.Append(application1);
            properties1.Append(documentSecurity1);
            properties1.Append(scaleCrop1);
            properties1.Append(headingPairs1);
            properties1.Append(titlesOfParts1);
            properties1.Append(company1);
            properties1.Append(linksUpToDate1);
            properties1.Append(sharedDocument1);
            properties1.Append(hyperlinksChanged1);
            properties1.Append(applicationVersion1);

            extendedFilePropertiesPart1.Properties = properties1;
        }

        // Generates content of workbookPart1.
        private void GenerateWorkbookPart1ContentS(WorkbookPart workbookPart1, string ruta)
        {
            Workbook workbook1 = new Workbook() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x15 xr xr6 xr10 xr2" } };
            workbook1.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            workbook1.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            workbook1.AddNamespaceDeclaration("x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main");
            workbook1.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            workbook1.AddNamespaceDeclaration("xr6", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6");
            workbook1.AddNamespaceDeclaration("xr10", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10");
            workbook1.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            FileVersion fileVersion1 = new FileVersion() { ApplicationName = "xl", LastEdited = "7", LowestEdited = "7", BuildVersion = "21929" };
            WorkbookProperties workbookProperties1 = new WorkbookProperties() { DefaultThemeVersion = (UInt32Value)166925U };

            AlternateContent alternateContent1 = new AlternateContent();
            alternateContent1.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");

            AlternateContentChoice alternateContentChoice1 = new AlternateContentChoice() { Requires = "x15" };

            X15ac.AbsolutePath absolutePath1 = new X15ac.AbsolutePath() { Url = ruta };
            absolutePath1.AddNamespaceDeclaration("x15ac", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac");

            alternateContentChoice1.Append(absolutePath1);

            alternateContent1.Append(alternateContentChoice1);

            OpenXmlUnknownElement openXmlUnknownElement1 = new OpenXmlUnknownElement("customElementName");

            BookViews bookViews1 = new BookViews();

            WorkbookView workbookView1 = new WorkbookView() { XWindow = -120, YWindow = -120, WindowWidth = (UInt32Value)24240U, WindowHeight = (UInt32Value)13140U };
            workbookView1.SetAttribute(new OpenXmlAttribute("xr2", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2", "{6E92DDDC-F9EF-4847-A83E-A1B64F60B9BD}"));

            bookViews1.Append(workbookView1);

            Sheets sheets1 = new Sheets();
            Sheet sheet1 = new Sheet() { Name = "Patronal", SheetId = (UInt32Value)1U, Id = "rId1" };
            Sheet sheet2 = new Sheet() { Name = "Asegurados", SheetId = (UInt32Value)2U, Id = "rId2" };
            Sheet sheet3 = new Sheet() { Name = "Movimientos", SheetId = (UInt32Value)3U, Id = "rId3" };
            Sheet sheet4 = new Sheet() { Name = "Subtotales", SheetId = (UInt32Value)4U, Id = "rId4" };
            Sheet sheet5 = new Sheet() { Name = "Totales", SheetId = (UInt32Value)5U, Id = "rId5" };

            sheets1.Append(sheet1);
            sheets1.Append(sheet2);
            sheets1.Append(sheet3);
            sheets1.Append(sheet4);
            sheets1.Append(sheet5);
            CalculationProperties calculationProperties1 = new CalculationProperties() { CalculationId = (UInt32Value)191029U };

            WorkbookExtensionList workbookExtensionList1 = new WorkbookExtensionList();

            WorkbookExtension workbookExtension1 = new WorkbookExtension() { Uri = "{140A7094-0E35-4892-8432-C4D2E57EDEB5}" };
            workbookExtension1.AddNamespaceDeclaration("x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main");
            X15.WorkbookProperties workbookProperties2 = new X15.WorkbookProperties() { ChartTrackingReferenceBase = true };

            workbookExtension1.Append(workbookProperties2);

            WorkbookExtension workbookExtension2 = new WorkbookExtension() { Uri = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}" };
            workbookExtension2.AddNamespaceDeclaration("xcalcf", "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures");

            OpenXmlUnknownElement openXmlUnknownElement2 = new OpenXmlUnknownElement("customElementName");

            workbookExtension2.Append(openXmlUnknownElement2);

            workbookExtensionList1.Append(workbookExtension1);
            workbookExtensionList1.Append(workbookExtension2);

            workbook1.Append(fileVersion1);
            workbook1.Append(workbookProperties1);
            workbook1.Append(alternateContent1);
            workbook1.Append(openXmlUnknownElement1);
            workbook1.Append(bookViews1);
            workbook1.Append(sheets1);
            workbook1.Append(calculationProperties1);
            workbook1.Append(workbookExtensionList1);

            workbookPart1.Workbook = workbook1;
        }
        private void GenerateWorkbookPart1ContentE(WorkbookPart workbookPart1)
        {
            var workbook1 = new Workbook();
            workbook1.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");

            var fileVersion1 = new FileVersion() { ApplicationName = "xl", LastEdited = "7", LowestEdited = "7", BuildVersion = "21929" };
            var workbookProperties1 = new WorkbookProperties() { DefaultThemeVersion = 166925U };

            var bookViews1 = new BookViews();
            bookViews1.Append(new WorkbookView());

            var sheets1 = new Sheets();
            sheets1.Append(new Sheet() { Name = "Bimestral", SheetId = 1U, Id = "rId1" });
            sheets1.Append(new Sheet() { Name = "Mensual", SheetId = 2U, Id = "rId2" });

            var calcProps = new CalculationProperties() { CalculationId = 191029U };

            workbook1.Append(fileVersion1);
            workbook1.Append(workbookProperties1);
            workbook1.Append(bookViews1);
            workbook1.Append(sheets1);
            workbook1.Append(calcProps);

            workbookPart1.Workbook = workbook1;
        }

        public void Validar(string path)
        {
            using (var doc = SpreadsheetDocument.Open(path, false))
            {
                var validator = new OpenXmlValidator();
                var errors = validator.Validate(doc).ToList();

                if (errors.Any())
                {
                    var sb = new StringBuilder();
                    foreach (var e in errors.Take(50))
                        sb.AppendLine($"{e.Description} | Path: {e.Path?.XPath}");
                    throw new Exception(sb.ToString());
                }
            }
        }


        public void ExcelSUA(string ruta, List<SUA> suas)
        {
            using (SpreadsheetDocument spreadsheetDocument = SpreadsheetDocument.Create(ruta, SpreadsheetDocumentType.Workbook))
            {

                string ucP = "";
                string ucA = "";
                string ucM = "";
                string ucS = "";
                string ucT = "";
                SheetData partSheetDataP = DatosP(suas, ref ucP);
                SheetData partSheetDataA = DatosA(suas, ref ucA);
                SheetData partSheetDataM = DatosM(suas, ref ucM);
                SheetData partSheetDataS = DatosS(suas, ref ucS);
                SheetData partSheetDataT = DatosT(suas, ref ucT);
                Columns ColumnasP = new Columns();
                Column columnP1 = new Column() { Min = (UInt32Value)1U, Max = (UInt32Value)1U, Width = 10.5703125D, BestFit = true, CustomWidth = false };
                Column columnP2 = new Column() { Min = (UInt32Value)2U, Max = (UInt32Value)2U, Width = 16.28515625D, BestFit = true, CustomWidth = false };
                Column columnP3 = new Column() { Min = (UInt32Value)3U, Max = (UInt32Value)3U, Width = 12.42578125D, BestFit = true, CustomWidth = false };
                Column columnP4 = new Column() { Min = (UInt32Value)4U, Max = (UInt32Value)4U, Width = 10.5703125D, BestFit = true, CustomWidth = false };
                Column columnP5 = new Column() { Min = (UInt32Value)5U, Max = (UInt32Value)5U, Width = 50.140625D, BestFit = true, CustomWidth = false };
                Column columnP6 = new Column() { Min = (UInt32Value)6U, Max = (UInt32Value)6U, Width = 63.85546875D, BestFit = true, CustomWidth = false };
                Column columnP7 = new Column() { Min = (UInt32Value)7U, Max = (UInt32Value)7U, Width = 17.7109375D, BestFit = true, CustomWidth = false };
                Column columnP8 = new Column() { Min = (UInt32Value)8U, Max = (UInt32Value)8U, Width = 6D, BestFit = true, CustomWidth = false };
                Column columnP9 = new Column() { Min = (UInt32Value)9U, Max = (UInt32Value)9U, Width = 14.42578125D, BestFit = true, CustomWidth = false };
                Column columnP10 = new Column() { Min = (UInt32Value)10U, Max = (UInt32Value)10U, Width = 15.140625D, BestFit = true, CustomWidth = false };
                Column columnP11 = new Column() { Min = (UInt32Value)11U, Max = (UInt32Value)11U, Width = 34.42578125D, BestFit = true, CustomWidth = false };
                Column columnP12 = new Column() { Min = (UInt32Value)12U, Max = (UInt32Value)12U, Width = 35.28515625D, BestFit = true, CustomWidth = false };
                Column columnP13 = new Column() { Min = (UInt32Value)13U, Max = (UInt32Value)13U, Width = 10.85546875D, BestFit = true, CustomWidth = false };
                Column columnP14 = new Column() { Min = (UInt32Value)14U, Max = (UInt32Value)14U, Width = 14D, BestFit = true, CustomWidth = false };
                Column columnP15 = new Column() { Min = (UInt32Value)15U, Max = (UInt32Value)15U, Width = 15D, BestFit = true, CustomWidth = false };
                Column columnP16 = new Column() { Min = (UInt32Value)16U, Max = (UInt32Value)16U, Width = 13.28515625D, BestFit = true, CustomWidth = false };
                Column columnP17 = new Column() { Min = (UInt32Value)17U, Max = (UInt32Value)17U, Width = 22.85546875D, BestFit = true, CustomWidth = false };

                ColumnasP.Append(columnP1);
                ColumnasP.Append(columnP2);
                ColumnasP.Append(columnP3);
                ColumnasP.Append(columnP4);
                ColumnasP.Append(columnP5);
                ColumnasP.Append(columnP6);
                ColumnasP.Append(columnP7);
                ColumnasP.Append(columnP8);
                ColumnasP.Append(columnP9);
                ColumnasP.Append(columnP10);
                ColumnasP.Append(columnP11);
                ColumnasP.Append(columnP12);
                ColumnasP.Append(columnP13);
                ColumnasP.Append(columnP14);
                ColumnasP.Append(columnP15);
                ColumnasP.Append(columnP16);
                ColumnasP.Append(columnP17);

                Columns ColumnasA = new Columns();
                Column columnA1 = new Column() { Min = (UInt32Value)1U, Max = (UInt32Value)1U, Width = 10.5703125D, BestFit = true, CustomWidth = false };
                Column columnA2 = new Column() { Min = (UInt32Value)2U, Max = (UInt32Value)2U, Width = 16.28515625D, BestFit = true, CustomWidth = false };
                Column columnA3 = new Column() { Min = (UInt32Value)3U, Max = (UInt32Value)3U, Width = 12.42578125D, BestFit = true, CustomWidth = false };
                Column columnA4 = new Column() { Min = (UInt32Value)4U, Max = (UInt32Value)4U, Width = 26.140625D, BestFit = true, CustomWidth = false };
                Column columnA5 = new Column() { Min = (UInt32Value)5U, Max = (UInt32Value)5U, Width = 17.42578125D, BestFit = true, CustomWidth = false };
                Column columnA6 = new Column() { Min = (UInt32Value)6U, Max = (UInt32Value)6U, Width = 23.28515625D, BestFit = true, CustomWidth = false };
                Column columnA7 = new Column() { Min = (UInt32Value)7U, Max = (UInt32Value)7U, Width = 16.140625D, BestFit = true, CustomWidth = false };
                Column columnA8 = new Column() { Min = (UInt32Value)8U, Max = (UInt32Value)8U, Width = 18.5703125D, BestFit = true, CustomWidth = false };
                Column columnA9 = new Column() { Min = (UInt32Value)9U, Max = (UInt32Value)9U, Width = 41.85546875D, BestFit = true, CustomWidth = false };
                Column columnA10 = new Column() { Min = (UInt32Value)10U, Max = (UInt32Value)10U, Width = 9D, BestFit = true, CustomWidth = false };
                Column columnA11 = new Column() { Min = (UInt32Value)11U, Max = (UInt32Value)11U, Width = 14.7109375D, BestFit = true, CustomWidth = false };
                Column columnA12 = new Column() { Min = (UInt32Value)12U, Max = (UInt32Value)13U, Width = 12.140625D, BestFit = true, CustomWidth = false };
                Column columnA13 = new Column() { Min = (UInt32Value)14U, Max = (UInt32Value)14U, Width = 18.28515625D, BestFit = true, CustomWidth = false };
                Column columnA14 = new Column() { Min = (UInt32Value)15U, Max = (UInt32Value)15U, Width = 12.42578125D, BestFit = true, CustomWidth = false };
                Column columnA15 = new Column() { Min = (UInt32Value)16U, Max = (UInt32Value)16U, Width = 9.42578125D, BestFit = true, CustomWidth = false };
                Column columnA16 = new Column() { Min = (UInt32Value)17U, Max = (UInt32Value)17U, Width = 10.28515625D, BestFit = true, CustomWidth = false };
                Column columnA17 = new Column() { Min = (UInt32Value)18U, Max = (UInt32Value)18U, Width = 21.5703125D, BestFit = true, CustomWidth = false };
                Column columnA18 = new Column() { Min = (UInt32Value)19U, Max = (UInt32Value)19U, Width = 26.85546875D, BestFit = true, CustomWidth = false };
                Column columnA19 = new Column() { Min = (UInt32Value)20U, Max = (UInt32Value)20U, Width = 13.85546875D, BestFit = true, CustomWidth = false };
                Column columnA20 = new Column() { Min = (UInt32Value)21U, Max = (UInt32Value)21U, Width = 14.85546875D, BestFit = true, CustomWidth = false };
                Column columnA21 = new Column() { Min = (UInt32Value)22U, Max = (UInt32Value)22U, Width = 10.42578125D, BestFit = true, CustomWidth = false };
                Column columnA22 = new Column() { Min = (UInt32Value)23U, Max = (UInt32Value)23U, Width = 22.28515625D, BestFit = true, CustomWidth = false };
                Column columnA23 = new Column() { Min = (UInt32Value)24U, Max = (UInt32Value)24U, Width = 16.42578125D, BestFit = true, CustomWidth = false };
                Column columnA24 = new Column() { Min = (UInt32Value)25U, Max = (UInt32Value)25U, Width = 22.140625D, BestFit = true, CustomWidth = false };
                Column columnA25 = new Column() { Min = (UInt32Value)26U, Max = (UInt32Value)26U, Width = 21D, BestFit = true, CustomWidth = false };
                Column columnA26 = new Column() { Min = (UInt32Value)27U, Max = (UInt32Value)27U, Width = 14.28515625D, BestFit = true, CustomWidth = false };
                Column columnA27 = new Column() { Min = (UInt32Value)28U, Max = (UInt32Value)28U, Width = 31.28515625D, BestFit = true, CustomWidth = false };
                Column columnA28 = new Column() { Min = (UInt32Value)29U, Max = (UInt32Value)29U, Width = 21.7109375D, BestFit = true, CustomWidth = false };
                Column columnA29 = new Column() { Min = (UInt32Value)30U, Max = (UInt32Value)30U, Width = 25.28515625D, BestFit = true, CustomWidth = false };
                Column columnA30 = new Column() { Min = (UInt32Value)31U, Max = (UInt32Value)31U, Width = 31.28515625D, BestFit = true, CustomWidth = false };
                Column columnA31 = new Column() { Min = (UInt32Value)32U, Max = (UInt32Value)32U, Width = 20.5703125D, BestFit = true, CustomWidth = false };
                Column columnA32 = new Column() { Min = (UInt32Value)33U, Max = (UInt32Value)33U, Width = 10.7109375D, BestFit = true, CustomWidth = false };
                Column columnA33 = new Column() { Min = (UInt32Value)34U, Max = (UInt32Value)34U, Width = 12.7109375D, BestFit = true, CustomWidth = false };
                ColumnasA.Append(columnA1);
                ColumnasA.Append(columnA2);
                ColumnasA.Append(columnA3);
                ColumnasA.Append(columnA4);
                ColumnasA.Append(columnA5);
                ColumnasA.Append(columnA6);
                ColumnasA.Append(columnA7);
                ColumnasA.Append(columnA8);
                ColumnasA.Append(columnA9);
                ColumnasA.Append(columnA10);
                ColumnasA.Append(columnA11);
                ColumnasA.Append(columnA12);
                ColumnasA.Append(columnA13);
                ColumnasA.Append(columnA14);
                ColumnasA.Append(columnA15);
                ColumnasA.Append(columnA16);
                ColumnasA.Append(columnA17);
                ColumnasA.Append(columnA18);
                ColumnasA.Append(columnA19);
                ColumnasA.Append(columnA20);
                ColumnasA.Append(columnA21);
                ColumnasA.Append(columnA22);
                ColumnasA.Append(columnA23);
                ColumnasA.Append(columnA24);
                ColumnasA.Append(columnA25);
                ColumnasA.Append(columnA26);
                ColumnasA.Append(columnA27);
                ColumnasA.Append(columnA28);
                ColumnasA.Append(columnA29);
                ColumnasA.Append(columnA30);
                ColumnasA.Append(columnA31);
                ColumnasA.Append(columnA32);
                ColumnasA.Append(columnA33);


                Columns ColumnasM = new Columns();
                Column columnM1 = new Column() { Min = (UInt32Value)1U, Max = (UInt32Value)1U, Width = 10.5703125D, BestFit = true, CustomWidth = false };
                Column columnM2 = new Column() { Min = (UInt32Value)2U, Max = (UInt32Value)2U, Width = 16.28515625D, BestFit = true, CustomWidth = false };
                Column columnM3 = new Column() { Min = (UInt32Value)3U, Max = (UInt32Value)3U, Width = 12D, BestFit = true, CustomWidth = false };
                Column columnM4 = new Column() { Min = (UInt32Value)4U, Max = (UInt32Value)4U, Width = 16.28515625D, BestFit = true, CustomWidth = false };
                Column columnM5 = new Column() { Min = (UInt32Value)5U, Max = (UInt32Value)5U, Width = 17.140625D, BestFit = true, CustomWidth = false };
                Column columnM6 = new Column() { Min = (UInt32Value)6U, Max = (UInt32Value)6U, Width = 16.42578125D, BestFit = true, CustomWidth = false };
                Column columnM7 = new Column() { Min = (UInt32Value)7U, Max = (UInt32Value)7U, Width = 15.5703125D, BestFit = true, CustomWidth = false };
                Column columnM8 = new Column() { Min = (UInt32Value)8U, Max = (UInt32Value)8U, Width = 4.5703125D, BestFit = true, CustomWidth = false };
                Column columnM9 = new Column() { Min = (UInt32Value)9U, Max = (UInt32Value)9U, Width = 9D, BestFit = true, CustomWidth = false };

                ColumnasM.Append(columnM1);
                ColumnasM.Append(columnM2);
                ColumnasM.Append(columnM3);
                ColumnasM.Append(columnM4);
                ColumnasM.Append(columnM5);
                ColumnasM.Append(columnM6);
                ColumnasM.Append(columnM7);
                ColumnasM.Append(columnM8);
                ColumnasM.Append(columnM9);

                Columns ColumnasS = new Columns();

                Column columnS1 = new Column() { Min = (UInt32Value)1U, Max = (UInt32Value)1U, Width = 10.5703125D, BestFit = true, CustomWidth = false };
                Column columnS2 = new Column() { Min = (UInt32Value)2U, Max = (UInt32Value)2U, Width = 16.28515625D, BestFit = true, CustomWidth = false };
                Column columnS3 = new Column() { Min = (UInt32Value)3U, Max = (UInt32Value)3U, Width = 13.7109375D, BestFit = true, CustomWidth = false };
                Column columnS4 = new Column() { Min = (UInt32Value)4U, Max = (UInt32Value)4U, Width = 9.42578125D, BestFit = true, CustomWidth = false };
                Column columnS5 = new Column() { Min = (UInt32Value)5U, Max = (UInt32Value)5U, Width = 18.7109375D, BestFit = true, CustomWidth = false };
                Column columnS6 = new Column() { Min = (UInt32Value)6U, Max = (UInt32Value)6U, Width = 14.7109375D, BestFit = true, CustomWidth = false };
                Column columnS7 = new Column() { Min = (UInt32Value)7U, Max = (UInt32Value)7U, Width = 12.5703125D, BestFit = true, CustomWidth = false };
                Column columnS8 = new Column() { Min = (UInt32Value)8U, Max = (UInt32Value)8U, Width = 10.42578125D, BestFit = true, CustomWidth = false };
                Column columnS9 = new Column() { Min = (UInt32Value)9U, Max = (UInt32Value)9U, Width = 21.7109375D, BestFit = true, CustomWidth = false };
                Column columnS10 = new Column() { Min = (UInt32Value)10U, Max = (UInt32Value)10U, Width = 27D, BestFit = true, CustomWidth = false };
                Column columnS11 = new Column() { Min = (UInt32Value)11U, Max = (UInt32Value)11U, Width = 16.85546875D, BestFit = true, CustomWidth = false };
                Column columnS12 = new Column() { Min = (UInt32Value)12U, Max = (UInt32Value)12U, Width = 15D, BestFit = true, CustomWidth = false };
                Column columnS13 = new Column() { Min = (UInt32Value)13U, Max = (UInt32Value)13U, Width = 11.5703125D, BestFit = true, CustomWidth = false };
                Column columnS14 = new Column() { Min = (UInt32Value)14U, Max = (UInt32Value)14U, Width = 13.28515625D, BestFit = true, CustomWidth = false };
                Column columnS15 = new Column() { Min = (UInt32Value)15U, Max = (UInt32Value)15U, Width = 17.7109375D, BestFit = true, CustomWidth = false };
                Column columnS16 = new Column() { Min = (UInt32Value)16U, Max = (UInt32Value)16U, Width = 13.7109375D, BestFit = true, CustomWidth = false };
                Column columnS17 = new Column() { Min = (UInt32Value)17U, Max = (UInt32Value)17U, Width = 6.5703125D, BestFit = true, CustomWidth = false };
                Column columnS18 = new Column() { Min = (UInt32Value)18U, Max = (UInt32Value)18U, Width = 15.28515625D, BestFit = true, CustomWidth = false };
                Column columnS19 = new Column() { Min = (UInt32Value)19U, Max = (UInt32Value)19U, Width = 12.5703125D, BestFit = true, CustomWidth = false };
                Column columnS20 = new Column() { Min = (UInt32Value)20U, Max = (UInt32Value)20U, Width = 17D, BestFit = true, CustomWidth = false };
                Column columnS21 = new Column() { Min = (UInt32Value)21U, Max = (UInt32Value)21U, Width = 13D, BestFit = true, CustomWidth = false };
                Column columnS22 = new Column() { Min = (UInt32Value)22U, Max = (UInt32Value)23U, Width = 20.7109375D, BestFit = true, CustomWidth = false };
                Column columnS23 = new Column() { Min = (UInt32Value)24U, Max = (UInt32Value)24U, Width = 21.42578125D, BestFit = true, CustomWidth = false };
                Column columnS24 = new Column() { Min = (UInt32Value)25U, Max = (UInt32Value)26U, Width = 12.85546875D, BestFit = true, CustomWidth = false };
                Column columnS25 = new Column() { Min = (UInt32Value)27U, Max = (UInt32Value)27U, Width = 19.5703125D, BestFit = true, CustomWidth = false };
                Column columnS26 = new Column() { Min = (UInt32Value)28U, Max = (UInt32Value)28U, Width = 7.140625D, BestFit = true, CustomWidth = false };

                ColumnasS.Append(columnS1);
                ColumnasS.Append(columnS2);
                ColumnasS.Append(columnS3);
                ColumnasS.Append(columnS4);
                ColumnasS.Append(columnS5);
                ColumnasS.Append(columnS6);
                ColumnasS.Append(columnS7);
                ColumnasS.Append(columnS8);
                ColumnasS.Append(columnS9);
                ColumnasS.Append(columnS10);
                ColumnasS.Append(columnS11);
                ColumnasS.Append(columnS12);
                ColumnasS.Append(columnS13);
                ColumnasS.Append(columnS14);
                ColumnasS.Append(columnS15);
                ColumnasS.Append(columnS16);
                ColumnasS.Append(columnS17);
                ColumnasS.Append(columnS18);
                ColumnasS.Append(columnS19);
                ColumnasS.Append(columnS20);
                ColumnasS.Append(columnS21);
                ColumnasS.Append(columnS22);
                ColumnasS.Append(columnS23);
                ColumnasS.Append(columnS24);
                ColumnasS.Append(columnS25);
                ColumnasS.Append(columnS26);
                Columns ColumnasT = new Columns();
                Column columnT1 = new Column() { Min = (UInt32Value)1U, Max = (UInt32Value)1U, Width = 10.5703125D, BestFit = true, CustomWidth = false };
                Column columnT2 = new Column() { Min = (UInt32Value)2U, Max = (UInt32Value)2U, Width = 16.28515625D, BestFit = true, CustomWidth = false };
                Column columnT3 = new Column() { Min = (UInt32Value)3U, Max = (UInt32Value)3U, Width = 13.7109375D, BestFit = true, CustomWidth = false };
                Column columnT4 = new Column() { Min = (UInt32Value)4U, Max = (UInt32Value)4U, Width = 9.42578125D, BestFit = true, CustomWidth = false };
                Column columnT5 = new Column() { Min = (UInt32Value)5U, Max = (UInt32Value)5U, Width = 17.5703125D, BestFit = true, CustomWidth = false };
                Column columnT6 = new Column() { Min = (UInt32Value)6U, Max = (UInt32Value)6U, Width = 13.42578125D, BestFit = true, CustomWidth = false };
                Column columnT7 = new Column() { Min = (UInt32Value)7U, Max = (UInt32Value)7U, Width = 13.140625D, BestFit = true, CustomWidth = false };
                Column columnT8 = new Column() { Min = (UInt32Value)8U, Max = (UInt32Value)8U, Width = 12.42578125D, BestFit = true, CustomWidth = false };
                Column columnT9 = new Column() { Min = (UInt32Value)9U, Max = (UInt32Value)9U, Width = 20.5703125D, BestFit = true, CustomWidth = false };
                Column columnT10 = new Column() { Min = (UInt32Value)10U, Max = (UInt32Value)10U, Width = 35.140625D, BestFit = true, CustomWidth = false };

                ColumnasT.Append(columnT1);
                ColumnasT.Append(columnT2);
                ColumnasT.Append(columnT3);
                ColumnasT.Append(columnT4);
                ColumnasT.Append(columnT5);
                ColumnasT.Append(columnT6);
                ColumnasT.Append(columnT7);
                ColumnasT.Append(columnT8);
                ColumnasT.Append(columnT9);
                ColumnasT.Append(columnT10);

                WorkbookPart workbookPart1 = spreadsheetDocument.AddWorkbookPart();
                GenerateWorkbookPartContent(workbookPart1, ruta);

                WorkbookStylesPart workbookStylesPart1 = workbookPart1.AddNewPart<WorkbookStylesPart>("rId6");
                GenerateWorkbookStylesPartContent(workbookStylesPart1);

                WorksheetPart worksheetPart1 = workbookPart1.AddNewPart<WorksheetPart>("rId1");
                WorksheetPart worksheetPart2 = workbookPart1.AddNewPart<WorksheetPart>("rId2");
                WorksheetPart worksheetPart3 = workbookPart1.AddNewPart<WorksheetPart>("rId3");
                WorksheetPart worksheetPart4 = workbookPart1.AddNewPart<WorksheetPart>("rId4");
                WorksheetPart worksheetPart5 = workbookPart1.AddNewPart<WorksheetPart>("rId5");

                NuevaHoja(worksheetPart1, partSheetDataP, ColumnasP, ucP);
                NuevaHoja(worksheetPart2, partSheetDataA, ColumnasA, ucA);
                NuevaHoja(worksheetPart3, partSheetDataM, ColumnasM, ucM);
                NuevaHoja(worksheetPart4, partSheetDataS, ColumnasS, ucS);
                NuevaHoja(worksheetPart5, partSheetDataT, ColumnasT, ucT);

            }

        }
        private int NumeroColumnas<T>()
        {
            Type type = typeof(T);
            int attributeCount = 0;
            foreach (PropertyInfo property in type.GetProperties())
            {
                attributeCount += 1;
            }
            return attributeCount;
        }

        private Workbook GenerateWorkbookPartContent(WorkbookPart workbookPart1, string ruta)
        {
            Workbook workbook1 = new Workbook() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x15 xr xr6 xr10 xr2" } };
            workbook1.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            workbook1.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            workbook1.AddNamespaceDeclaration("x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main");
            workbook1.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            workbook1.AddNamespaceDeclaration("xr6", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6");
            workbook1.AddNamespaceDeclaration("xr10", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10");
            workbook1.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            FileVersion fileVersion1 = new FileVersion() { ApplicationName = "xl", LastEdited = "7", LowestEdited = "7", BuildVersion = "21929" };
            WorkbookProperties workbookProperties1 = new WorkbookProperties() { DefaultThemeVersion = (UInt32Value)166925U };

            AlternateContent alternateContent1 = new AlternateContent();
            alternateContent1.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");

            AlternateContentChoice alternateContentChoice1 = new AlternateContentChoice() { Requires = "x15" };

            X15ac.AbsolutePath absolutePath1 = new X15ac.AbsolutePath() { Url = ruta };
            absolutePath1.AddNamespaceDeclaration("x15ac", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac");

            alternateContentChoice1.Append(absolutePath1);

            alternateContent1.Append(alternateContentChoice1);

            OpenXmlUnknownElement openXmlUnknownElement1 = new OpenXmlUnknownElement("customElementName");

            BookViews bookViews1 = new BookViews();

            WorkbookView workbookView1 = new WorkbookView() { XWindow = -120, YWindow = -120, WindowWidth = (UInt32Value)24240U, WindowHeight = (UInt32Value)13140U };
            workbookView1.SetAttribute(new OpenXmlAttribute("xr2", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2", "{6E92DDDC-F9EF-4847-A83E-A1B64F60B9BD}"));

            bookViews1.Append(workbookView1);

            Sheets sheets1 = new Sheets();
            Sheet sheet1 = new Sheet() { Name = "Patronal", SheetId = (UInt32Value)1U, Id = "rId1" };
            Sheet sheet2 = new Sheet() { Name = "Asegurados", SheetId = (UInt32Value)2U, Id = "rId2" };
            Sheet sheet3 = new Sheet() { Name = "Movimientos", SheetId = (UInt32Value)3U, Id = "rId3" };
            Sheet sheet4 = new Sheet() { Name = "Subtotales", SheetId = (UInt32Value)4U, Id = "rId4" };
            Sheet sheet5 = new Sheet() { Name = "Totales", SheetId = (UInt32Value)5U, Id = "rId5" };


            sheets1.Append(sheet1);
            sheets1.Append(sheet2);
            sheets1.Append(sheet3);
            sheets1.Append(sheet4);
            sheets1.Append(sheet5);
            CalculationProperties calculationProperties1 = new CalculationProperties() { CalculationId = (UInt32Value)191029U };

            WorkbookExtensionList workbookExtensionList1 = new WorkbookExtensionList();

            WorkbookExtension workbookExtension1 = new WorkbookExtension() { Uri = "{140A7094-0E35-4892-8432-C4D2E57EDEB5}" };
            workbookExtension1.AddNamespaceDeclaration("x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main");
            X15.WorkbookProperties workbookProperties2 = new X15.WorkbookProperties() { ChartTrackingReferenceBase = true };

            workbookExtension1.Append(workbookProperties2);

            WorkbookExtension workbookExtension2 = new WorkbookExtension() { Uri = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}" };
            workbookExtension2.AddNamespaceDeclaration("xcalcf", "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures");

            OpenXmlUnknownElement openXmlUnknownElement2 = new OpenXmlUnknownElement("customElementName");

            workbookExtension2.Append(openXmlUnknownElement2);

            workbookExtensionList1.Append(workbookExtension1);
            workbookExtensionList1.Append(workbookExtension2);

            workbook1.Append(fileVersion1);
            workbook1.Append(workbookProperties1);
            workbook1.Append(alternateContent1);
            workbook1.Append(openXmlUnknownElement1);
            workbook1.Append(bookViews1);
            workbook1.Append(sheets1);
            workbook1.Append(calculationProperties1);
            workbook1.Append(workbookExtensionList1);
            return workbook1;
        }


        private void DatosM(List<Movimiento> data, WorksheetPart worksheetPart3)
        {
            Worksheet worksheet3 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac xr xr2 xr3" } };
            worksheet3.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            worksheet3.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            worksheet3.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
            worksheet3.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            worksheet3.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            worksheet3.AddNamespaceDeclaration("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
            worksheet3.SetAttribute(new OpenXmlAttribute("xr", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "{5B64B29F-EC12-4821-A487-6A3869FD47EA}"));

            SheetDimension sheetDimension3 = new SheetDimension() { Reference = "A1:Q4" };

            SheetViews sheetViews3 = new SheetViews();
            SheetView sheetView3 = new SheetView() { TabSelected = false, WorkbookViewId = 0U };
            sheetViews3.Append(sheetView3);

            SheetFormatProperties sheetFormatProperties3 = new SheetFormatProperties() { BaseColumnWidth = 10U, DefaultRowHeight = 15D, DyDescent = 0.25D };

            Columns columns3 = new Columns();
            columns3.Append(new Column() { Min = 1U, Max = 1U, Width = 7.14D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 2U, Max = 2U, Width = 13.14D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 3U, Max = 3U, Width = 13.57D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 4U, Max = 4U, Width = 12.86D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 5U, Max = 5U, Width = 16.00D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 6U, Max = 6U, Width = 13.29D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 7U, Max = 7U, Width = 15.14D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 8U, Max = 8U, Width = 15.14D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 9U, Max = 9U, Width = 6.29D, BestFit = true, CustomWidth = false });
            columns3.Append(new Column() { Min = 10U, Max = 10U, Width = 15.43D, BestFit = true, CustomWidth = false });

            SheetData sheetData3 = new SheetData();

            UInt32Value filaM = 1U;

            // ========================
            // HEADER (StyleIndex 2U)
            // ========================
            Row row = new Row() { RowIndex = filaM };

            row.Append(new Cell() { CellReference = "A" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Mes") });
            row.Append(new Cell() { CellReference = "B" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Registro Patronal") });
            row.Append(new Cell() { CellReference = "C" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("NSS") });
            row.Append(new Cell() { CellReference = "D" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Tipo Movimiento") });
            row.Append(new Cell() { CellReference = "E" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("FechaMovimiento") });
            row.Append(new Cell() { CellReference = "F" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Folio incapacidad") });
            row.Append(new Cell() { CellReference = "G" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Tipo Descuento") });
            row.Append(new Cell() { CellReference = "H" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Valor Descuento") });
            row.Append(new Cell() { CellReference = "I" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Días") });
            row.Append(new Cell() { CellReference = "J" + filaM, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("SDI") });

            sheetData3.Append(row);
            filaM++;

            // ========================
            // DATA ROWS
            // ========================
            foreach (Movimiento p in data)
            {
                Row rowD = new Row() { RowIndex = filaM, Height = 25U, CustomHeight = true };

                // Strings -> 1U (texto con borde)
                rowD.Append(new Cell() { CellReference = "A" + filaM, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Mes ?? "") });
                rowD.Append(new Cell() { CellReference = "B" + filaM, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.RegistroPatronal ?? "") });
                rowD.Append(new Cell() { CellReference = "C" + filaM, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.NSS ?? "") });
                rowD.Append(new Cell() { CellReference = "D" + filaM, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.TipoMovimiento ?? "") });

                // Fecha -> 7U (y como Number/OADate)
                var cellFecha = new Cell() { CellReference = "E" + filaM, StyleIndex = 7U };
                if (p.FechaMovimiento.HasValue)
                {
                    cellFecha.DataType = CellValues.Number;
                    cellFecha.CellValue = new CellValue(p.FechaMovimiento.Value.ToOADate().ToString(CultureInfo.InvariantCulture));
                }
                else
                {
                    // si quieres vacío, déjalo como string vacío
                    cellFecha.DataType = CellValues.String;
                    cellFecha.CellValue = new CellValue("");
                }
                rowD.Append(cellFecha);

                rowD.Append(new Cell() { CellReference = "F" + filaM, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.FolioIncapacidad ?? "") });

                // Tipo de Descuento -> normalmente dinero -> 4U (moneda)
                rowD.Append(new Cell()
                {
                    CellReference = "G" + filaM,
                    StyleIndex = 1U,
                    DataType = CellValues.String,
                    CellValue = new CellValue(p.TipoDescuento)
                });

                // ValorDescuento -> normalmente dinero -> 4U (moneda)
                rowD.Append(new Cell()
                {
                    CellReference = "H" + filaM,
                    StyleIndex = 4U,
                    DataType = CellValues.Number,
                    CellValue = new CellValue(Convert.ToDecimal(p.ValorDescuento).ToString(CultureInfo.InvariantCulture))
                });
                // Dias -> entero -> 5U
                rowD.Append(new Cell()
                {
                    CellReference = "I" + filaM,
                    StyleIndex = 5U,
                    DataType = CellValues.Number,
                    CellValue = new CellValue(Convert.ToInt32(p.Dias).ToString(CultureInfo.InvariantCulture))
                });

                // SDI -> decimal 2 -> 6U
                rowD.Append(new Cell()
                {
                    CellReference = "J" + filaM,
                    StyleIndex = 6U,
                    DataType = CellValues.Number,
                    CellValue = new CellValue(Convert.ToDecimal(p.SDI).ToString(CultureInfo.InvariantCulture))
                });

                sheetData3.Append(rowD);
                filaM++;
            }

            PageMargins pageMargins3 = new PageMargins() { Left = 0.7D, Right = 0.7D, Top = 0.75D, Bottom = 0.75D, Header = 0.3D, Footer = 0.3D };
            PageSetup pageSetup1 = new PageSetup() { Orientation = OrientationValues.Portrait, HorizontalDpi = 4294967293U, VerticalDpi = 0U, Id = "rId3" };

            worksheet3.Append(sheetDimension3);
            worksheet3.Append(sheetViews3);
            worksheet3.Append(sheetFormatProperties3);
            worksheet3.Append(columns3);
            worksheet3.Append(sheetData3);
            worksheet3.Append(pageMargins3);
            worksheet3.Append(pageSetup1);

            worksheetPart3.Worksheet = worksheet3;
        }


        private SheetData DatosM(List<SUA> data, ref string uc)
        {
            SheetData sheetData1 = new SheetData();

            UInt32Value filaM = 1;

            Row row = new Row() { RowIndex = filaM };

            Cell header0 = new Cell() { CellReference = "A" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Mes") };
            row.Append(header0);

            Cell header1 = new Cell() { CellReference = "B" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Registro Patronal") };
            row.Append(header1);

            Cell header2 = new Cell() { CellReference = "C" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("NSS") };
            row.Append(header2);

            Cell header3 = new Cell() { CellReference = "D" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Tipo Movimiento") };
            row.Append(header3);

            Cell header4 = new Cell() { CellReference = "E" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("FechaMovimiento") };
            row.Append(header4);

            Cell header5 = new Cell() { CellReference = "F" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Folio incapacidad") };
            row.Append(header5);

            Cell header6 = new Cell() { CellReference = "G" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Valor Descuento") };
            row.Append(header6);

            Cell header7 = new Cell() { CellReference = "H" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Días") };
            row.Append(header7);

            Cell header8 = new Cell() { CellReference = "I" + filaM.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("SDI") };
            row.Append(header8);
            sheetData1.Append(row);
            filaM++;

            foreach (SUA sua in data)
            {
                foreach (Movimiento p in sua.Movimientos)
                {
                    Row rowD = new Row() { RowIndex = filaM };

                    Cell datos0 = new Cell() { CellReference = "A" + filaM.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(sua.Mes.Descripcion) };
                    rowD.Append(datos0);

                    Cell datos1 = new Cell() { CellReference = "B" + filaM.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.RegistroPatronal) };
                    rowD.Append(datos1);

                    Cell datos2 = new Cell() { CellReference = "C" + filaM.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.NSS) };
                    rowD.Append(datos2);

                    Cell datos3 = new Cell() { CellReference = "D" + filaM.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.TipoMovimiento) };
                    rowD.Append(datos3);

                    Cell datos4 = new Cell() { CellReference = "E" + filaM.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.FechaMovimiento == null ? "" : p.FechaMovimiento.Value.ToString("dd/MM/yyyy")) };
                    rowD.Append(datos4);

                    Cell datos5 = new Cell() { CellReference = "F" + filaM.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.FolioIncapacidad) };
                    rowD.Append(datos5);

                    Cell datos6 = new Cell() { CellReference = "G" + filaM.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.ValorDescuento.ToString()) };
                    rowD.Append(datos6);

                    Cell datos7 = new Cell() { CellReference = "H" + filaM.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.Dias.ToString()) };
                    rowD.Append(datos7);

                    Cell datos8 = new Cell() { CellReference = "I" + filaM.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.SDI.ToString()) };
                    rowD.Append(datos8);

                    sheetData1.Append(rowD);
                    uc = "I" + filaM;
                    filaM++;
                }
            }
            return sheetData1;
        }

        private void DatosP(List<Patronal> data, WorksheetPart worksheetPart1)
        {
            Worksheet worksheet1 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac xr xr2 xr3" } };
            worksheet1.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            worksheet1.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            worksheet1.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
            worksheet1.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            worksheet1.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            worksheet1.AddNamespaceDeclaration("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
            worksheet1.SetAttribute(new OpenXmlAttribute("xr", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "{5B64B29F-EC12-4821-A487-6A3869FD47EA}"));

            SheetDimension sheetDimension1 = new SheetDimension()
            {
                Reference = "A1:Q" + (data.Count + 1).ToString()
            };

            SheetViews sheetViews1 = new SheetViews();
            sheetViews1.Append(new SheetView() { TabSelected = true, WorkbookViewId = 0U });

            SheetFormatProperties sheetFormatProperties1 = new SheetFormatProperties()
            {
                BaseColumnWidth = 10U,
                DefaultRowHeight = 15D,
                DyDescent = 0.25D
            };

            Columns columns1 = new Columns();

            columns1.Append(new Column() { Min = 1U, Max = 1U, Width = 10.5703125D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 2U, Max = 2U, Width = 13.14D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 3U, Max = 3U, Width = 14D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 4U, Max = 4U, Width = 7.71D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 5U, Max = 5U, Width = 50.0D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 6U, Max = 6U, Width = 64.00D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 7U, Max = 7U, Width = 17.7109375D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 8U, Max = 8U, Width = 11D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 9U, Max = 9U, Width = 16.86D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 10U, Max = 10U, Width = 10D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 11U, Max = 11U, Width = 13.71D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 12U, Max = 12U, Width = 45.86D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 13U, Max = 13U, Width = 12.29D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 14U, Max = 14U, Width = 16.00D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 15U, Max = 15U, Width = 14.29D, BestFit = false, CustomWidth = true });
            columns1.Append(new Column() { Min = 16U, Max = 16U, Width = 13.57D, BestFit = false, CustomWidth = true });

            SheetData sheetData1 = new SheetData();

            UInt32Value filaP = 1U;

            Row header = new Row() { RowIndex = filaP };
            header.Append(new Cell() { CellReference = "A" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Mes") });
            header.Append(new Cell() { CellReference = "B" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Registro Patronal") });
            header.Append(new Cell() { CellReference = "C" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("RFC") });
            header.Append(new Cell() { CellReference = "D" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Folio Disco") });
            header.Append(new Cell() { CellReference = "E" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Nombre") });
            header.Append(new Cell() { CellReference = "F" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Domicilio") });
            header.Append(new Cell() { CellReference = "G" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Entidad Federativa") });
            header.Append(new Cell() { CellReference = "H" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("CP") });
            header.Append(new Cell() { CellReference = "I" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Teléfono") });
            header.Append(new Cell() { CellReference = "J" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Prima de Riesgo") });
            header.Append(new Cell() { CellReference = "K" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Inicio Vigencia Prima Riesgo") });
            header.Append(new Cell() { CellReference = "L" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Actividad") });
            header.Append(new Cell() { CellReference = "M" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Delegación") });
            header.Append(new Cell() { CellReference = "N" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Subdelegación") });
            header.Append(new Cell() { CellReference = "O" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Área Geográfica") });
            header.Append(new Cell() { CellReference = "P" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Días cotizados") });
            header.Append(new Cell() { CellReference = "Q" + filaP, StyleIndex = 2U, DataType = CellValues.String, CellValue = new CellValue("Número de trabajadores") });

            sheetData1.Append(header);
            filaP++;

            foreach (Patronal p in data.OrderBy(x => x.RegistroPatronal).ThenBy(x => x.Mes))
            {
                Row rowD = new Row() { RowIndex = filaP };

                rowD.Append(new Cell() { CellReference = "A" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Mes) });
                rowD.Append(new Cell() { CellReference = "B" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.RegistroPatronal) });
                rowD.Append(new Cell() { CellReference = "C" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.RFC) });
                rowD.Append(new Cell() { CellReference = "D" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.FolioDisco) });
                rowD.Append(new Cell() { CellReference = "E" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Nombre) });
                rowD.Append(new Cell() { CellReference = "F" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Domicilio) });
                rowD.Append(new Cell() { CellReference = "G" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.EntidadFederativa) });
                rowD.Append(new Cell() { CellReference = "H" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.CP) });
                rowD.Append(new Cell() { CellReference = "I" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Telefono) });

                rowD.Append(new Cell()
                {
                    CellReference = "J" + filaP,
                    StyleIndex = 1U,
                    DataType = CellValues.String,
                    CellValue = new CellValue(p.PrimaRiesgos)
                });

                Cell fecha = new Cell() { CellReference = "K" + filaP, StyleIndex = 7U };
                fecha.DataType = CellValues.Number;
                fecha.CellValue = new CellValue(p.InicioVigenciaPrimaRiesgos.Value.ToOADate().ToString(System.Globalization.CultureInfo.InvariantCulture));
                rowD.Append(fecha);

                rowD.Append(new Cell() { CellReference = "L" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Actividad) });
                rowD.Append(new Cell() { CellReference = "M" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Delegacion) });
                rowD.Append(new Cell() { CellReference = "N" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.SubDelegacion) });
                rowD.Append(new Cell() { CellReference = "O" + filaP, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.AreaGeografica) });

                rowD.Append(new Cell()
                {
                    CellReference = "P" + filaP,
                    StyleIndex = 5U,
                    DataType = CellValues.Number,
                    CellValue = new CellValue(p.DiasCotizados.Value.ToString(System.Globalization.CultureInfo.InvariantCulture))
                });

                rowD.Append(new Cell()
                {
                    CellReference = "Q" + filaP,
                    StyleIndex = 5U,
                    DataType = CellValues.Number,
                    CellValue = new CellValue(p.NumeroTrabajadores.ToString(System.Globalization.CultureInfo.InvariantCulture))
                });

                sheetData1.Append(rowD);
                filaP++;
            }

            PageMargins pageMargins1 = new PageMargins() { Left = 0.7D, Right = 0.7D, Top = 0.75D, Bottom = 0.75D, Header = 0.3D, Footer = 0.3D };
            PageSetup pageSetup1 = new PageSetup() { Orientation = OrientationValues.Portrait, HorizontalDpi = 4294967293U, VerticalDpi = 0U, Id = "rId1" };

            worksheet1.Append(sheetDimension1);
            worksheet1.Append(sheetViews1);
            worksheet1.Append(sheetFormatProperties1);
            worksheet1.Append(columns1);
            worksheet1.Append(sheetData1);
            worksheet1.Append(pageMargins1);
            worksheet1.Append(pageSetup1);

            worksheetPart1.Worksheet = worksheet1;
        }

        private SheetData DatosP(List<SUA> data, ref string uc)
        {
            SheetData sheetData1 = new SheetData();

            UInt32Value filaP = 1;

            Row row = new Row() { RowIndex = filaP };

            Cell header0 = new Cell() { CellReference = "A" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Mes") } };
            row.Append(header0);

            Cell header1 = new Cell() { CellReference = "B" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Registro Patronal") } };
            row.Append(header1);

            Cell header2 = new Cell() { CellReference = "C" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("RFC") } };
            row.Append(header2);

            Cell header3 = new Cell() { CellReference = "D" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Folio Disco") } };
            row.Append(header3);

            Cell header4 = new Cell() { CellReference = "E" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Nombre") } };
            row.Append(header4);

            Cell header5 = new Cell() { CellReference = "F" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Domicilio") } };
            row.Append(header5);

            Cell header6 = new Cell() { CellReference = "G" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Entidad Federativa") } };
            row.Append(header6);

            Cell header7 = new Cell() { CellReference = "H" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("CP") } };
            row.Append(header7);

            Cell header8 = new Cell() { CellReference = "I" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Teléfono") } };
            row.Append(header8);

            Cell header9 = new Cell() { CellReference = "J" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Prima de Riesgo") } };
            row.Append(header9);

            Cell header10 = new Cell() { CellReference = "K" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Inicio de Vigencia de Prima de Riesgo") } };
            row.Append(header10);

            Cell header11 = new Cell() { CellReference = "L" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Actividad") } };
            row.Append(header11);

            Cell header12 = new Cell() { CellReference = "M" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Delegación") } };
            row.Append(header12);

            Cell header13 = new Cell() { CellReference = "N" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Subdelegación") } };
            row.Append(header13);

            Cell header14 = new Cell() { CellReference = "O" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Área Geográfica") } };
            row.Append(header14);

            Cell header15 = new Cell() { CellReference = "P" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Días cotizados") } };
            row.Append(header15);

            Cell header16 = new Cell() { CellReference = "Q" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue() { Text = CleanAttributeName("Numero de trabajadores") } };
            row.Append(header16);
            sheetData1.Append(row);
            filaP++;
            foreach (SUA sua in data)
            {
                foreach (Patronal p in sua.Patronales.OrderBy(x => x.RegistroPatronal).ThenBy(x => x.Mes))
                {

                    Row rowD = new Row() { RowIndex = filaP };

                    Cell datos0 = new Cell() { CellReference = "A" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(sua.Mes.Descripcion) };
                    rowD.Append(datos0);

                    Cell datos1 = new Cell() { CellReference = "B" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.RegistroPatronal) };
                    rowD.Append(datos1);

                    Cell datos2 = new Cell() { CellReference = "C" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.RFC) };
                    rowD.Append(datos2);

                    Cell datos3 = new Cell() { CellReference = "D" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.FolioDisco) };
                    rowD.Append(datos3);

                    Cell datos4 = new Cell() { CellReference = "E" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.Nombre) };
                    rowD.Append(datos4);

                    Cell datos5 = new Cell() { CellReference = "F" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.Domicilio) };
                    rowD.Append(datos5);

                    Cell datos6 = new Cell() { CellReference = "G" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.EntidadFederativa) };
                    rowD.Append(datos6);

                    Cell datos7 = new Cell() { CellReference = "H" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.CP) };
                    rowD.Append(datos7);

                    Cell datos8 = new Cell() { CellReference = "I" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.Telefono) };
                    rowD.Append(datos8);

                    Cell datos9 = new Cell() { CellReference = "J" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.PrimaRiesgos) };
                    rowD.Append(datos9);

                    Cell datos10 = new Cell() { CellReference = "K" + filaP.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.InicioVigenciaPrimaRiesgos.ToString()) };
                    rowD.Append(datos10);

                    Cell datos11 = new Cell() { CellReference = "L" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.Actividad) };
                    rowD.Append(datos11);

                    Cell datos12 = new Cell() { CellReference = "M" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.Delegacion) };
                    rowD.Append(datos12);

                    Cell datos13 = new Cell() { CellReference = "N" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.SubDelegacion) };
                    rowD.Append(datos13);

                    Cell datos14 = new Cell() { CellReference = "O" + filaP.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.AreaGeografica) };
                    rowD.Append(datos14);

                    Cell datos15 = new Cell() { CellReference = "P" + filaP.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.DiasCotizados.ToString()) };
                    rowD.Append(datos15);

                    Cell datos16 = new Cell() { CellReference = "Q" + filaP.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.NumeroTrabajadores.ToString()) };
                    rowD.Append(datos16);
                    sheetData1.Append(rowD);
                    uc = "Q" + filaP;
                    filaP++;
                }
            }

            return sheetData1;
        }
        private void DatosB(List<Bimestral> data, WorksheetPart worksheetPart2)
        {
            Worksheet worksheet1 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac xr xr2 xr3" } };
            worksheet1.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            worksheet1.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            worksheet1.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
            worksheet1.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            worksheet1.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            worksheet1.AddNamespaceDeclaration("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
            worksheet1.SetAttribute(new OpenXmlAttribute("xr", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "{C9143950-81F3-4963-8AC2-741E1B11D642}"));
            SheetDimension sheetDimension1 = new SheetDimension() { Reference = "A1:S18" };

            SheetViews sheetViews1 = new SheetViews();

            SheetView sheetView1 = new SheetView() { TabSelected = true, WorkbookViewId = (UInt32Value)0U };
            Selection selection1 = new Selection() { ActiveCell = "B18", SequenceOfReferences = new ListValue<StringValue>() { InnerText = "B18" } };

            sheetView1.Append(selection1);

            sheetViews1.Append(sheetView1);
            SheetFormatProperties sheetFormatProperties1 = new SheetFormatProperties() { BaseColumnWidth = (UInt32Value)10U, DefaultRowHeight = 14.25D, DyDescent = 0.25D };

            Columns columns1 = new Columns();
            Column column1 = new Column() { Min = (UInt32Value)1U, Max = (UInt32Value)1U, Width = 15D, BestFit = true, CustomWidth = true };
            Column column2 = new Column() { Min = (UInt32Value)2U, Max = (UInt32Value)2U, Width = 53.5703125D, BestFit = true, CustomWidth = true };
            Column column3 = new Column() { Min = (UInt32Value)3U, Max = (UInt32Value)19U, Width = 20D, BestFit = true, CustomWidth = true };

            columns1.Append(column1);
            columns1.Append(column2);
            columns1.Append(column3);

            SheetData sheetData1 = new SheetData();
            uint filaA = 1;
            Row rowH = new Row() { RowIndex = filaA };

            rowH.AppendChild(Txt("A" + filaA, 2U, "NSS"));
            rowH.AppendChild(Txt("B" + filaA, 2U, "Nombre"));
            rowH.AppendChild(Txt("C" + filaA, 2U, "Origen del Movimiento"));
            rowH.AppendChild(Txt("D" + filaA, 2U, "Tipo de movimiento"));
            rowH.AppendChild(Txt("E" + filaA, 2U, "Fecha del movimiento"));
            rowH.AppendChild(Txt("F" + filaA, 2U, "Días"));
            rowH.AppendChild(Txt("G" + filaA, 2U, "Salario Diario"));
            rowH.AppendChild(Txt("H" + filaA, 2U, "Retiro"));
            rowH.AppendChild(Txt("I" + filaA, 2U, "Cesantía en Edad Avanzada y Vejez (Patronal)"));
            rowH.AppendChild(Txt("J" + filaA, 2U, "Cesantía en Edad Avanzada y Vejez (Obrero)"));
            rowH.AppendChild(Txt("K" + filaA, 2U, "Subtotal RCV"));
            rowH.AppendChild(Txt("L" + filaA, 2U, "Aportacion Patronal"));
            rowH.AppendChild(Txt("M" + filaA, 2U, "Tipo de descuento"));
            rowH.AppendChild(Txt("N" + filaA, 2U, "Valor de descuento"));
            rowH.AppendChild(Txt("O" + filaA, 2U, "Número de credito"));
            rowH.AppendChild(Txt("P" + filaA, 2U, "Amortización"));
            rowH.AppendChild(Txt("Q" + filaA, 2U, "Subtotal INFONAVIT"));
            rowH.AppendChild(Txt("R" + filaA, 2U, "Total"));

            sheetData1.AppendChild(rowH);


            foreach (Bimestral p in data)
            {
                filaA++;
                Row rowD = new Row() { RowIndex = filaA };

                int? origenMovimiento = null;
                if (int.TryParse(p.OrigendelMovimiento, out int om))
                    origenMovimiento = om;
                int? tipoMovimiento = null;
                if (int.TryParse(p.TipodelMovimiento, out int tm))
                    tipoMovimiento = tm;

                rowD.AppendChild(Txt("A" + filaA, 1U, p.NSS));
                rowD.AppendChild(Txt("B" + filaA, 1U, p.Nombre));
                rowD.AppendChild(IntNum("C" + filaA, 5U, origenMovimiento));
                rowD.AppendChild(IntNum("D" + filaA, 5U, tipoMovimiento));

                // Fecha REAL (no string)
                
                rowD.AppendChild(DateCell("E" + filaA, 7U, p.FechadelMovimiento));

                // Días entero
                rowD.AppendChild(IntNum("F" + filaA, 5U, p.Días));

                // Decimales 2
                rowD.AppendChild(Num("G" + filaA, 6U, p.SalarioDiario));
                rowD.AppendChild(Num("H" + filaA, 6U, p.Retiro));
                rowD.AppendChild(Num("I" + filaA, 6U, p.CesantíaenEdadAvanzadayVejezPatronal));
                rowD.AppendChild(Num("J" + filaA, 6U, p.CesantíaenEdadAvanzadayVejezObrero));
                rowD.AppendChild(Num("K" + filaA, 6U, p.SubtotalRCV));
                rowD.AppendChild(Num("L" + filaA, 6U, p.AportaciónPatronal));

                // Tipo descuento: si es numérico (ej 1/2/3) úsalo como entero
                // si realmente es texto (ej "VSM", "%", etc.), cámbialo a Txt(...)
                rowD.AppendChild(Txt("M" + filaA, 1U, p.TipodeDescuento?.ToString() ?? ""));

                rowD.AppendChild(Num("N" + filaA, 6U, p.ValordeDescuento));

                // Número de crédito: si puede tener ceros a la izquierda, debe ser TEXTO.
                rowD.AppendChild(Txt("O" + filaA, 1U, p.NúmerodeCrédito));

                rowD.AppendChild(Num("P" + filaA, 6U, p.Amortización));
                rowD.AppendChild(Num("Q" + filaA, 6U, p.SubtotalInfonavit));
                rowD.AppendChild(Num("R" + filaA, 6U, p.Total));


                sheetData1.Append(rowD);
            }
            filaA++;

            PageMargins pageMargins1 = new PageMargins() { Left = 0.7D, Right = 0.7D, Top = 0.75D, Bottom = 0.75D, Header = 0.3D, Footer = 0.3D };

            worksheet1.Append(sheetDimension1);
            worksheet1.Append(sheetViews1);
            worksheet1.Append(sheetFormatProperties1);
            worksheet1.Append(columns1);
            worksheet1.Append(sheetData1);
            worksheet1.Append(pageMargins1);

            worksheetPart2.Worksheet = worksheet1;

        }

        //private void DatosB(List<Bimestral> data, WorksheetPart worksheetPart2)
        //{
        //    Worksheet worksheet2 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac xr xr2 xr3" } };
        //    worksheet2.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        //    worksheet2.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        //    worksheet2.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
        //    worksheet2.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
        //    worksheet2.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
        //    worksheet2.AddNamespaceDeclaration("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
        //    worksheet2.SetAttribute(new OpenXmlAttribute("xr", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "{445BD59D-BE34-47CE-9FD2-803CAF52F0BB}"));

        //    SheetViews sheetViews2 = new SheetViews(new SheetView() { WorkbookViewId = 0U });
        //    SheetFormatProperties sheetFormatProperties2 = new SheetFormatProperties() { BaseColumnWidth = 10U, DefaultRowHeight = 15D, DyDescent = 0.25D };

        //    Columns columns2 = new Columns();
        //    columns2.Append(new Column() { Min = 1U, Max = 1U, Width = 15, BestFit = true, CustomWidth = true });
        //    columns2.Append(new Column() { Min = 2U, Max = 2U, Width = 41.85546875D, BestFit = true, CustomWidth = true });
        //    columns2.Append(new Column() { Min = 3U, Max = 19U, Width = 20, BestFit = true, CustomWidth = true });

        //    SheetData sheetData2 = new SheetData();

        //    uint filaA = 1;

        //    // ===== Header =====
        //    Row rowH = new Row() { RowIndex = filaA };
        //    rowH.Append(
        //        Txt("A" + filaA, 2U, "NSS"),
        //        Txt("B" + filaA, 2U, "Nombre"),
        //        Txt("C" + filaA, 2U, "Origen del Movimiento"),
        //        Txt("D" + filaA, 2U, "Tipo de movimiento"),
        //        Txt("E" + filaA, 2U, "Fecha del movimiento"),
        //        Txt("F" + filaA, 2U, "Días"),
        //        Txt("G" + filaA, 2U, "Salario Diario"),
        //        Txt("H" + filaA, 2U, "Retiro"),
        //        Txt("I" + filaA, 2U, "Cesantía en Edad Avanzada y Vejez (Patronal)"),
        //        Txt("J" + filaA, 2U, "Cesantía en Edad Avanzada y Vejez (Obrero)"),
        //        Txt("K" + filaA, 2U, "Subtotal RCV"),
        //        Txt("L" + filaA, 2U, "Aportacion Patronal"),
        //        Txt("M" + filaA, 2U, "Tipo de descuento"),
        //        Txt("N" + filaA, 2U, "Valor de descuento"),
        //        Txt("O" + filaA, 2U, "Número de credito"),
        //        Txt("P" + filaA, 2U, "Amortización"),
        //        Txt("Q" + filaA, 2U, "Subtotal INFONAVIT"),
        //        Txt("R" + filaA, 2U, "Total")
        //    );
        //    sheetData2.Append(rowH);
        //    filaA++;

        //    // ===== Rows =====
        //    foreach (Bimestral p in data)
        //    {
        //        Row rowD = new Row() { RowIndex = filaA };

        //        rowD.Append(
        //            Txt("A" + filaA, 1U, p.NSS),
        //            Txt("B" + filaA, 1U, p.Nombre),
        //            Txt("C" + filaA, 1U, p.OrigendelMovimiento),
        //            Txt("D" + filaA, 1U, p.TipodelMovimiento),

        //            // Fecha REAL (no string)
        //            DateCell("E" + filaA, 7U, p.FechadelMovimiento),

        //            // Días entero
        //            IntNum("F" + filaA, 5U, p.Días),

        //            // Decimales 2
        //            Num("G" + filaA, 6U, p.SalarioDiario),
        //            Num("H" + filaA, 6U, p.Retiro),
        //            Num("I" + filaA, 6U, p.CesantíaenEdadAvanzadayVejezPatronal),
        //            Num("J" + filaA, 6U, p.CesantíaenEdadAvanzadayVejezObrero),
        //            Num("K" + filaA, 6U, p.SubtotalRCV),
        //            Num("L" + filaA, 6U, p.AportaciónPatronal),

        //            // Tipo descuento: si es numérico (ej 1/2/3) úsalo como entero
        //            // si realmente es texto (ej "VSM", "%", etc.), cámbialo a Txt(...)
        //            Txt("M" + filaA, 1U, p.TipodeDescuento?.ToString() ?? ""),

        //            Num("N" + filaA, 6U, p.ValordeDescuento),

        //            // Número de crédito: si puede tener ceros a la izquierda, debe ser TEXTO.
        //            Txt("O" + filaA, 1U, p.NúmerodeCrédito),

        //            Num("P" + filaA, 6U, p.Amortización),
        //            Num("Q" + filaA, 6U, p.SubtotalInfonavit),
        //            Num("R" + filaA, 6U, p.Total)
        //        );

        //        sheetData2.Append(rowD);
        //        filaA++;
        //    }

        //    PageMargins pageMargins2 = new PageMargins() { Left = 0.7D, Right = 0.7D, Top = 0.75D, Bottom = 0.75D, Header = 0.3D, Footer = 0.3D };

        //    worksheet2.Append(sheetViews2);
        //    worksheet2.Append(sheetFormatProperties2);
        //    worksheet2.Append(columns2);
        //    worksheet2.Append(sheetData2);
        //    worksheet2.Append(pageMargins2);

        //    worksheetPart2.Worksheet = worksheet2;
        //}
        private static Cell Txt(string cellRef, uint styleIndex, string value)
        {
            return new Cell
            {
                CellReference = cellRef,
                StyleIndex = styleIndex,
                DataType = CellValues.String,
                CellValue = new CellValue(value ?? "")
            };
        }


        private static Cell Num(string cellRef, uint styleIndex, double value)
        {
            if (value == 0)
            {
                return new Cell
                {
                    CellReference = cellRef,
                    StyleIndex = styleIndex,
                    DataType = CellValues.String,
                    CellValue = new CellValue("")
                };
            }
            else
            {
                // Excel SIEMPRE espera punto decimal (InvariantCulture)
                return new Cell
                {
                    CellReference = cellRef,
                    StyleIndex = styleIndex,
                    DataType = CellValues.Number,
                    CellValue = new CellValue(value.ToString(CultureInfo.InvariantCulture))
                };
            }
        }

        private static Cell NumNullable(string cellRef, uint styleIndex, decimal? value)
        {
            if (value == null) return Txt(cellRef, 1U, ""); // o Number vacío si prefieres
            return new Cell
            {
                CellReference = cellRef,
                StyleIndex = styleIndex,
                DataType = CellValues.Number,
                CellValue = new CellValue(value.Value.ToString(CultureInfo.InvariantCulture))
            };
        }

        private static Cell IntNum(string cellRef, uint styleIndex, int? value)
        {
            if (value == null)
                return new Cell
                {
                    CellReference = cellRef,
                    StyleIndex = styleIndex,
                    DataType = CellValues.String,
                    CellValue = new CellValue("")
                };
            else
                return new Cell
                {
                    CellReference = cellRef,
                    StyleIndex = styleIndex,
                    DataType = CellValues.Number,
                    CellValue = new CellValue(value.Value.ToString(CultureInfo.InvariantCulture))
                };
        }

        private static Cell DateCell(string cellRef, uint styleIndex, DateTime? date)
        {
            if (date==null || date == DateTime.MinValue)
            {
                // Si no hay fecha, dejamos la celda vacía (puede ser String vacío o Number vacío, según prefieras)
                return new Cell
                {
                    CellReference = cellRef,
                    StyleIndex = styleIndex,
                    DataType = CellValues.String,
                    CellValue = new CellValue("")
                };
            }
            // Fecha REAL en Excel = OADate (número), y el formato lo da StyleIndex 7
            return new Cell
            {
                CellReference = cellRef,
                StyleIndex = styleIndex,
                DataType = CellValues.Number,
                CellValue = new CellValue(date.Value.ToOADate().ToString(CultureInfo.InvariantCulture))
            };
        }

        private void DatosMes(List<Mensual> data, WorksheetPart worksheetPart2)
        {
            Worksheet worksheet2 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac xr xr2 xr3" } };
            worksheet2.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            worksheet2.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            worksheet2.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
            worksheet2.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            worksheet2.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            worksheet2.AddNamespaceDeclaration("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
            worksheet2.SetAttribute(new OpenXmlAttribute("xr", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "{B1903CB7-00D6-4F46-9722-47B9303E3432}"));
            SheetDimension sheetDimension2 = new SheetDimension() { Reference = "A1:R2" };

            SheetViews sheetViews2 = new SheetViews();

            SheetView sheetView2 = new SheetView() { WorkbookViewId = (UInt32Value)0U };
            Selection selection2 = new Selection() { ActiveCell = "B21", SequenceOfReferences = new ListValue<StringValue>() { InnerText = "B21" } };

            sheetView2.Append(selection2);

            sheetViews2.Append(sheetView2);
            SheetFormatProperties sheetFormatProperties2 = new SheetFormatProperties() { BaseColumnWidth = (UInt32Value)10U, DefaultRowHeight = 14.25D, DyDescent = 0.25D };

            Columns columns2 = new Columns();
            Column column4 = new Column() { Min = (UInt32Value)1U, Max = (UInt32Value)1U, Width = 15D, BestFit = true, CustomWidth = true };
            Column column5 = new Column() { Min = (UInt32Value)2U, Max = (UInt32Value)2U, Width = 41.85546875D, BestFit = true, CustomWidth = true };
            Column column6 = new Column() { Min = (UInt32Value)3U, Max = (UInt32Value)19U, Width = 20D, BestFit = true, CustomWidth = true };

            columns2.Append(column4);
            columns2.Append(column5);
            columns2.Append(column6);

            SheetData sheetData2 = new SheetData();


            uint filaA = 1;

            // Header
            Row rowH = new Row() { RowIndex = filaA };

            rowH.AppendChild(Txt("A" + filaA, 2U, "NSS"));
            rowH.AppendChild(Txt("B" + filaA, 2U, "Nombre"));
            rowH.AppendChild(Txt("C" + filaA, 2U, "Origen del Movimiento"));
            rowH.AppendChild(Txt("D" + filaA, 2U, "Tipo de movimiento"));
            rowH.AppendChild(Txt("E" + filaA, 2U, "Fecha del movimiento"));
            rowH.AppendChild(Txt("F" + filaA, 2U, "Días"));
            rowH.AppendChild(Txt("G" + filaA, 2U, "Salario Diario"));
            rowH.AppendChild(Txt("H" + filaA, 2U, "Cuota fija"));
            rowH.AppendChild(Txt("I" + filaA, 2U, "Excedente Patronal"));
            rowH.AppendChild(Txt("J" + filaA, 2U, "Excedente Obrero"));
            rowH.AppendChild(Txt("K" + filaA, 2U, "Prestaciones en dinero Patronal"));
            rowH.AppendChild(Txt("L" + filaA, 2U, "Prestaciones en dinero Obrero"));
            rowH.AppendChild(Txt("M" + filaA, 2U, "Gastos medicos y pensionados Patronal"));
            rowH.AppendChild(Txt("N" + filaA, 2U, "Gastos medicos y pensionados Obrero"));
            rowH.AppendChild(Txt("O" + filaA, 2U, "Riesgos de trabajo"));
            rowH.AppendChild(Txt("P" + filaA, 2U, "Invalidez y vida Patronal"));
            rowH.AppendChild(Txt("Q" + filaA, 2U, "Invalidez y vida Obrero"));
            rowH.AppendChild(Txt("R" + filaA, 2U, "Guarderias y prestaciones sociales"));
            rowH.AppendChild(Txt("S" + filaA, 2U, "Total"));

            sheetData2.AppendChild(rowH);
            filaA++;

            foreach (Mensual p in data)
            {
                Row rowD = new Row() { RowIndex = filaA };
                int? omov = null;
                if (p.OrigendelMovimiento != "")
                {
                    if(int.TryParse(p.OrigendelMovimiento, out int om))
                        omov = om;
                }

                int? tmov = null;
                if (p.TipodelMovimiento != "")
                {
                    if (int.TryParse(p.TipodelMovimiento, out int tm))
                        tmov = tm;
                }


                rowD.AppendChild(Txt("A" + filaA, 1U, p.NSS));
                rowD.AppendChild(Txt("B" + filaA, 1U, p.Nombre));
                rowD.AppendChild(IntNum("C" + filaA, 5U, omov));
                rowD.AppendChild(IntNum("D" + filaA, 5U,tmov));
                rowD.AppendChild(DateCell("E" + filaA, 7U, p.FechadelMovimiento));
                rowD.AppendChild(IntNum("F" + filaA, 5U, p.Días));
                rowD.AppendChild(Num("G" + filaA, 6U, p.SalarioDiario));
                rowD.AppendChild(Num("H" + filaA, 6U, p.CuotaFija));
                rowD.AppendChild(Num("I" + filaA, 6U, p.ExcedentePatronal));
                rowD.AppendChild(Num("J" + filaA, 6U, p.ExcedenteObrero));
                rowD.AppendChild(Num("K" + filaA, 6U, p.PrestacionesenDineroPatronal));
                rowD.AppendChild(Num("L" + filaA, 6U, p.PrestacionesenDineroObrero));
                rowD.AppendChild(Num("M" + filaA, 6U, p.GastosMédicosyPensionadosPatronal));
                rowD.AppendChild(Num("N" + filaA, 6U, p.GastosMédicosyPensionadosObrero));
                rowD.AppendChild(Num("O" + filaA, 6U, p.RiesgosdeTrabajo));
                rowD.AppendChild(Num("P" + filaA, 6U, p.InvalidezyVidaPatronal));
                rowD.AppendChild(Num("Q" + filaA, 6U, p.InvalidezyVidaObrero));
                rowD.AppendChild(Num("R" + filaA, 6U, p.GuarderíasyPrestacionesSociales));
                rowD.AppendChild(Num("S" + filaA, 6U, p.Total));

                sheetData2.AppendChild(rowD);
                filaA++;
            }

            PageMargins pageMargins2 = new PageMargins() { Left = 0.7D, Right = 0.7D, Top = 0.75D, Bottom = 0.75D, Header = 0.3D, Footer = 0.3D };

            worksheet2.AppendChild(sheetDimension2);
            worksheet2.AppendChild(sheetViews2);
            worksheet2.AppendChild(sheetFormatProperties2);
            worksheet2.AppendChild(columns2);
            worksheet2.AppendChild(sheetData2);
            worksheet2.AppendChild(pageMargins2);

            worksheetPart2.Worksheet = worksheet2;

        }

        private void DatosA(List<Asegurado> data, WorksheetPart worksheetPart2)
        {
            Worksheet worksheet2 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac xr xr2 xr3" } };
            worksheet2.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            worksheet2.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            worksheet2.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
            worksheet2.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            worksheet2.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            worksheet2.AddNamespaceDeclaration("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
            worksheet2.SetAttribute(new OpenXmlAttribute("xr", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "{445BD59D-BE34-47CE-9FD2-803CAF52F0BB}"));
            SheetDimension sheetDimension2 = new SheetDimension() { Reference = "A1:AH386" };

            SheetViews sheetViews2 = new SheetViews();
            SheetView sheetView2 = new SheetView() { WorkbookViewId = (UInt32Value)0U };

            sheetViews2.Append(sheetView2);
            SheetFormatProperties sheetFormatProperties2 = new SheetFormatProperties() { BaseColumnWidth = (UInt32Value)10U, DefaultRowHeight = 15D, DyDescent = 0.25D };

            Columns columns2 = new Columns();
            Column column10 = new Column() { Min = (UInt32Value)1U, Max = (UInt32Value)1U, Width = 9.86D, BestFit = true, CustomWidth = false };
            Column column11 = new Column() { Min = (UInt32Value)2U, Max = (UInt32Value)2U, Width = 15.56D, BestFit = true, CustomWidth = false };
            Column column12 = new Column() { Min = (UInt32Value)3U, Max = (UInt32Value)3U, Width = 14.43D, BestFit = true, CustomWidth = false };
            Column column13 = new Column() { Min = (UInt32Value)4U, Max = (UInt32Value)4U, Width = 23.57D, BestFit = true, CustomWidth = false };
            Column column14 = new Column() { Min = (UInt32Value)5U, Max = (UInt32Value)5U, Width = 18.57D, BestFit = true, CustomWidth = false };
            Column column15 = new Column() { Min = (UInt32Value)6U, Max = (UInt32Value)6U, Width = 22.57D, BestFit = true, CustomWidth = false };
            Column column16 = new Column() { Min = (UInt32Value)7U, Max = (UInt32Value)7U, Width = 12.71D, BestFit = true, CustomWidth = false };
            Column column17 = new Column() { Min = (UInt32Value)8U, Max = (UInt32Value)8U, Width = 15.29D, BestFit = true, CustomWidth = false };
            Column column18 = new Column() { Min = (UInt32Value)9U, Max = (UInt32Value)9U, Width = 49.86D, BestFit = true, CustomWidth = false };
            Column column19 = new Column() { Min = (UInt32Value)10U, Max = (UInt32Value)10U, Width = 10.14D, BestFit = true, CustomWidth = false };
            Column column20 = new Column() { Min = (UInt32Value)11U, Max = (UInt32Value)11U, Width = 12.43D, BestFit = true, CustomWidth = false };
            Column column21 = new Column() { Min = (UInt32Value)12U, Max = (UInt32Value)13U, Width = 9.86D, BestFit = true, CustomWidth = false };
            Column column22 = new Column() { Min = (UInt32Value)14U, Max = (UInt32Value)14U, Width = 8.86D, BestFit = true, CustomWidth = false };
            Column column23 = new Column() { Min = (UInt32Value)15U, Max = (UInt32Value)15U, Width = 12.86D, BestFit = true, CustomWidth = false };

            Column column24 = new Column() { Min = (UInt32Value)16U, Max = (UInt32Value)16U, Width = 14.43D, BestFit = true, CustomWidth = false };

            Column column25 = new Column() { Min = (UInt32Value)17U, Max = (UInt32Value)17U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column26 = new Column() { Min = (UInt32Value)18U, Max = (UInt32Value)18U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column27 = new Column() { Min = (UInt32Value)19U, Max = (UInt32Value)19U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column28 = new Column() { Min = (UInt32Value)20U, Max = (UInt32Value)20U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column29 = new Column() { Min = (UInt32Value)21U, Max = (UInt32Value)21U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column30 = new Column() { Min = (UInt32Value)22U, Max = (UInt32Value)22U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column31 = new Column() { Min = (UInt32Value)23U, Max = (UInt32Value)23U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column32 = new Column() { Min = (UInt32Value)24U, Max = (UInt32Value)24U, Width = 17.29D, BestFit = true, CustomWidth = false };

            Column column33 = new Column() { Min = (UInt32Value)25U, Max = (UInt32Value)25U, Width = 14.43D, BestFit = true, CustomWidth = false };
            Column column34 = new Column() { Min = (UInt32Value)26U, Max = (UInt32Value)26U, Width = 14.43D, BestFit = true, CustomWidth = false };
            Column column35 = new Column() { Min = (UInt32Value)27U, Max = (UInt32Value)27U, Width = 14.43D, BestFit = true, CustomWidth = false };

            Column column36 = new Column() { Min = (UInt32Value)28U, Max = (UInt32Value)28U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column37 = new Column() { Min = (UInt32Value)29U, Max = (UInt32Value)29U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column38 = new Column() { Min = (UInt32Value)30U, Max = (UInt32Value)30U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column39 = new Column() { Min = (UInt32Value)31U, Max = (UInt32Value)31U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column40 = new Column() { Min = (UInt32Value)32U, Max = (UInt32Value)32U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column41 = new Column() { Min = (UInt32Value)33U, Max = (UInt32Value)33U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column42 = new Column() { Min = (UInt32Value)34U, Max = (UInt32Value)34U, Width = 17.29D, BestFit = true, CustomWidth = false };
            Column column43 = new Column() { Min = (UInt32Value)34U, Max = (UInt32Value)34U, Width = 17.29D, BestFit = true, CustomWidth = false };

            columns2.Append(column10);
            columns2.Append(column11);
            columns2.Append(column12);
            columns2.Append(column13);
            columns2.Append(column14);
            columns2.Append(column15);
            columns2.Append(column16);
            columns2.Append(column17);
            columns2.Append(column18);
            columns2.Append(column19);
            columns2.Append(column20);
            columns2.Append(column21);
            columns2.Append(column22);
            columns2.Append(column23);
            columns2.Append(column24);
            columns2.Append(column25);
            columns2.Append(column26);
            columns2.Append(column27);
            columns2.Append(column28);
            columns2.Append(column29);
            columns2.Append(column30);
            columns2.Append(column31);
            columns2.Append(column32);
            columns2.Append(column33);
            columns2.Append(column34);
            columns2.Append(column35);
            columns2.Append(column36);
            columns2.Append(column37);
            columns2.Append(column38);
            columns2.Append(column39);
            columns2.Append(column40);
            columns2.Append(column41);
            columns2.Append(column42);
            columns2.Append(column43);

            SheetData sheetData2 = new SheetData();


            UInt32Value filaA = 1;

            Row row = new Row() { RowIndex = filaA };

            Cell header0 = new Cell() { CellReference = "A" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Mes") };
            row.Append(header0);
            Cell header1 = new Cell() { CellReference = "B" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Registro Patronal") };
            row.Append(header1);
            Cell header2 = new Cell() { CellReference = "C" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("RFC Patrón") };
            row.Append(header2);
            Cell header3 = new Cell() { CellReference = "D" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Numero de Seguridad Social") };
            row.Append(header3);
            Cell header4 = new Cell() { CellReference = "E" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("RFC Asegurado") };
            row.Append(header4);
            Cell header5 = new Cell() { CellReference = "F" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("CURP") };
            row.Append(header5);
            Cell header6 = new Cell() { CellReference = "G" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Crédito Infonavit") };
            row.Append(header6);
            Cell header7 = new Cell() { CellReference = "H" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Fecha Inicio Credito") };
            row.Append(header7);
            Cell header8 = new Cell() { CellReference = "I" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Nombre") };
            row.Append(header8);
            Cell header9 = new Cell() { CellReference = "J" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("SDI") };
            row.Append(header9);
            Cell header10 = new Cell() { CellReference = "K" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Tipo Trabajador") };
            row.Append(header10);
            Cell header11 = new Cell() { CellReference = "L" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Tipo Jornada") };
            row.Append(header11);
            Cell header12 = new Cell() { CellReference = "M" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Dias del Mes") };
            row.Append(header12);
            Cell header13 = new Cell() { CellReference = "N" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Días de Incapacidad") };
            row.Append(header13);
            Cell header14 = new Cell() { CellReference = "O" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Ausentismos") };
            row.Append(header14);
            Cell header15 = new Cell() { CellReference = "P" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cuota fija") };
            row.Append(header15);
            Cell header16 = new Cell() { CellReference = "Q" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Excedente") };
            row.Append(header16);

            Cell header17 = new Cell() { CellReference = "R" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Prestaciones en dinero") };
            row.Append(header17);

            Cell header18 = new Cell() { CellReference = "S" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Gastos Medicos Pensionados") };
            row.Append(header18);

            Cell header19 = new Cell() { CellReference = "T" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Riesgo Trabajo") };
            row.Append(header19);

            Cell header20 = new Cell() { CellReference = "U" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Invalidez y Vida") };
            row.Append(header20);

            Cell header21 = new Cell() { CellReference = "V" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Guarderías") };
            row.Append(header21);

            Cell header22 = new Cell() { CellReference = "W" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización y recargos") };
            row.Append(header22);

            Cell header23 = new Cell() { CellReference = "X" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Días del Bimestre") };
            row.Append(header23);

            Cell header24 = new Cell() { CellReference = "Y" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Incapacidades Bimestre") };
            row.Append(header24);

            Cell header25 = new Cell() { CellReference = "Z" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Ausentismos Bimestre") };
            row.Append(header25);

            Cell header26 = new Cell() { CellReference = "AA" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Retiro Patronal") };
            row.Append(header26);

            Cell header27 = new Cell() { CellReference = "AB" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización y recargos Bimestral") };
            row.Append(header27);

            Cell header28 = new Cell() { CellReference = "AC" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cesantia y vejéz Patrón") };
            row.Append(header28);

            Cell header29 = new Cell() { CellReference = "AD" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cesantia y vejéz Trabajador") };
            row.Append(header29);

            Cell header30 = new Cell() { CellReference = "AE" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización y recargos Bimestral") };
            row.Append(header30);

            Cell header31 = new Cell() { CellReference = "AF" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportación Voluntaria") };
            row.Append(header31);

            Cell header32 = new Cell() { CellReference = "AG" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportacion") };
            row.Append(header32);

            Cell header33 = new Cell() { CellReference = "AH" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Amortización") };
            row.Append(header33);
            sheetData2.Append(row);
            filaA++;

            foreach (Asegurado p in data)
            {

                Row rowD = new Row() { RowIndex = filaA, Height = 25U, CustomHeight = true };

                // A..G strings: 1U OK
                Cell datos0 = new Cell() { CellReference = "A" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Mes) };
                rowD.Append(datos0);

                Cell datos1 = new Cell() { CellReference = "B" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.RegistroPatronal) };
                rowD.Append(datos1);

                Cell datos2 = new Cell() { CellReference = "C" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.RFCPatrón) };
                rowD.Append(datos2);

                Cell datos3 = new Cell() { CellReference = "D" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.NumeroSeguridadSocial) };
                rowD.Append(datos3);

                Cell datos4 = new Cell() { CellReference = "E" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.RFCAsegurado) };
                rowD.Append(datos4);

                Cell datos5 = new Cell() { CellReference = "F" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.CURP) };
                rowD.Append(datos5);

                Cell datos6 = new Cell() { CellReference = "G" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.CreditoInfonavit) };
                rowD.Append(datos6);

                // H fecha: usa StyleIndex 7U y DataType Number (no string)
                Cell datos7 = new Cell() { CellReference = "H" + filaA, StyleIndex = 7U };
                if (p.FechaInicioCredito.HasValue)
                {
                    // Excel date serial
                    datos7.DataType = CellValues.Number;
                    datos7.CellValue = new CellValue(p.FechaInicioCredito.Value.ToOADate().ToString(System.Globalization.CultureInfo.InvariantCulture));
                }
                else
                {
                    datos7.DataType = CellValues.String;
                    datos7.CellValue = new CellValue("");
                }
                rowD.Append(datos7);

                // I nombre string
                Cell datos8 = new Cell() { CellReference = "I" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.Nombre) };
                rowD.Append(datos8);

                // J SDI: normalmente es decimal (no moneda) -> 6U
                Cell datos9 = new Cell() { CellReference = "J" + filaA, StyleIndex = 6U, DataType = CellValues.Number, CellValue = new CellValue(p.SDI.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos9);

                // K/L strings
                Cell datos10 = new Cell() { CellReference = "K" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.TipoTrabajador) };
                rowD.Append(datos10);

                Cell datos11 = new Cell() { CellReference = "L" + filaA, StyleIndex = 1U, DataType = CellValues.String, CellValue = new CellValue(p.TipoJornada) };
                rowD.Append(datos11);

                // M..O enteros -> 5U
                Cell datos12 = new Cell() { CellReference = "M" + filaA, StyleIndex = 5U, DataType = CellValues.Number, CellValue = new CellValue(p.DiasMes.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos12);

                Cell datos13 = new Cell() { CellReference = "N" + filaA, StyleIndex = 5U, DataType = CellValues.Number, CellValue = new CellValue(p.DiasIncapacidad.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos13);

                Cell datos14 = new Cell() { CellReference = "O" + filaA, StyleIndex = 5U, DataType = CellValues.Number, CellValue = new CellValue(p.Ausentismos.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos14);

                // P..AH importes: casi seguro son moneda -> 4U
                Cell datos15 = new Cell() { CellReference = "P" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.CuotaFija.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos15);

                Cell datos16 = new Cell() { CellReference = "Q" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.Excedente.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos16);

                Cell datos17 = new Cell() { CellReference = "R" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.PrestacionesenDinero.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos17);

                Cell datos18 = new Cell() { CellReference = "S" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.GastosMédicosPensionados.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos18);

                Cell datos19 = new Cell() { CellReference = "T" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.RiesgoTrabajo.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos19);

                Cell datos20 = new Cell() { CellReference = "U" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.InvalidezyVida.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos20);

                Cell datos21 = new Cell() { CellReference = "V" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.Guarderias.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos21);

                Cell datos22 = new Cell() { CellReference = "W" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.ActualizacionyRecargos.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos22);

                Cell datos23 = new Cell() { CellReference = "X" + filaA, StyleIndex = 5U, DataType = CellValues.Number, CellValue = new CellValue(p.DiasBimestre.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos23);

                Cell datos24 = new Cell() { CellReference = "Y" + filaA, StyleIndex = 5U, DataType = CellValues.Number, CellValue = new CellValue(p.IncapacidadesBimestre.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos24);

                Cell datos25 = new Cell() { CellReference = "Z" + filaA, StyleIndex = 5U, DataType = CellValues.Number, CellValue = new CellValue(p.AusentismoBimestre.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos25);

                // AA..AH importes -> 4U (si son dinero)
                Cell datos26 = new Cell() { CellReference = "AA" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.RetiroPatronal.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos26);

                Cell datos27 = new Cell() { CellReference = "AB" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.ActualizacionRecargosBimestral.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos27);

                Cell datos28 = new Cell() { CellReference = "AC" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.CesantiayVejezPatronal.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos28);

                Cell datos29 = new Cell() { CellReference = "AD" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.CesantiayVejezTrabajador.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos29);

                Cell datos30 = new Cell() { CellReference = "AE" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.ActualizacionyRecargosBimestral.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos30);

                Cell datos31 = new Cell() { CellReference = "AF" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.AportaciónVoluntaria.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos31);

                Cell datos32 = new Cell() { CellReference = "AG" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.Aportación.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos32);

                Cell datos33 = new Cell() { CellReference = "AH" + filaA, StyleIndex = 4U, DataType = CellValues.Number, CellValue = new CellValue(p.Amortización.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)) };
                rowD.Append(datos33);

                sheetData2.Append(rowD);
                filaA++;
            }

            PageMargins pageMargins2 = new PageMargins() { Left = 0.7D, Right = 0.7D, Top = 0.75D, Bottom = 0.75D, Header = 0.3D, Footer = 0.3D };

            worksheet2.Append(sheetDimension2);
            worksheet2.Append(sheetViews2);
            worksheet2.Append(sheetFormatProperties2);
            worksheet2.Append(columns2);
            worksheet2.Append(sheetData2);
            worksheet2.Append(pageMargins2);

            worksheetPart2.Worksheet = worksheet2;

        }

        private SheetData DatosA(List<SUA> data, ref string uc)
        {
            SheetData sheetData1 = new SheetData();

            UInt32Value filaA = 1;

            Row row = new Row() { RowIndex = filaA };

            Cell header0 = new Cell() { CellReference = "A" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Mes") };
            row.Append(header0);

            Cell header1 = new Cell() { CellReference = "B" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Registro Patronal") };
            row.Append(header1);

            Cell header2 = new Cell() { CellReference = "C" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("RFC Patrón") };
            row.Append(header2);

            Cell header3 = new Cell() { CellReference = "D" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Numero de Seguridad Social") };
            row.Append(header3);

            Cell header4 = new Cell() { CellReference = "E" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("RFC Asegurado") };
            row.Append(header4);

            Cell header5 = new Cell() { CellReference = "F" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("CURP") };
            row.Append(header5);

            Cell header6 = new Cell() { CellReference = "G" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Crédito Infonavit") };
            row.Append(header6);

            Cell header7 = new Cell() { CellReference = "H" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Fecha Inicio Credito") };
            row.Append(header7);

            Cell header8 = new Cell() { CellReference = "I" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Nombre") };
            row.Append(header8);

            Cell header9 = new Cell() { CellReference = "J" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("SDI") };
            row.Append(header9);

            Cell header10 = new Cell() { CellReference = "K" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Tipo Trabajador") };
            row.Append(header10);

            Cell header11 = new Cell() { CellReference = "L" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Tipo Jornada") };
            row.Append(header11);

            Cell header12 = new Cell() { CellReference = "M" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Dias del Mes") };
            row.Append(header12);

            Cell header13 = new Cell() { CellReference = "N" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Días de Incapacidad") };
            row.Append(header13);

            Cell header14 = new Cell() { CellReference = "O" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Ausentismos") };
            row.Append(header14);

            Cell header15 = new Cell() { CellReference = "P" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cuota fija") };
            row.Append(header15);

            Cell header16 = new Cell() { CellReference = "Q" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Excedente") };
            row.Append(header16);

            Cell header17 = new Cell() { CellReference = "R" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Prestaciones en dinero") };
            row.Append(header17);

            Cell header18 = new Cell() { CellReference = "S" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Gastos Medicos Pensionados") };
            row.Append(header18);

            Cell header19 = new Cell() { CellReference = "T" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Riesgo Trabajo") };
            row.Append(header19);

            Cell header20 = new Cell() { CellReference = "U" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Invalidez y Vida") };
            row.Append(header20);

            Cell header21 = new Cell() { CellReference = "V" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Guarderías") };
            row.Append(header21);

            Cell header22 = new Cell() { CellReference = "W" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización y recargos") };
            row.Append(header22);

            Cell header23 = new Cell() { CellReference = "X" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Días del Bimestre") };
            row.Append(header23);

            Cell header24 = new Cell() { CellReference = "Y" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Incapacidades Bimestre") };
            row.Append(header24);

            Cell header25 = new Cell() { CellReference = "Z" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Ausentismos Bimestre") };
            row.Append(header25);

            Cell header26 = new Cell() { CellReference = "AA" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Retiro Patronal") };
            row.Append(header26);

            Cell header27 = new Cell() { CellReference = "AB" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización y recargos Bimestral") };
            row.Append(header27);

            Cell header28 = new Cell() { CellReference = "AC" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cesantia y vejéz Patrón") };
            row.Append(header28);

            Cell header29 = new Cell() { CellReference = "AD" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cesantia y vejéz Trabajador") };
            row.Append(header29);

            Cell header30 = new Cell() { CellReference = "AE" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización y recargos Bimestral") };
            row.Append(header30);

            Cell header31 = new Cell() { CellReference = "AF" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportación Voluntaria") };
            row.Append(header31);

            Cell header32 = new Cell() { CellReference = "AG" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportacion") };
            row.Append(header32);

            Cell header33 = new Cell() { CellReference = "AH" + filaA.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Amortización") };
            row.Append(header33);
            sheetData1.Append(row);
            filaA++;
            foreach (SUA sua in data)
                foreach (Asegurado p in sua.Asegurados)
                {

                    Row rowD = new Row() { RowIndex = filaA };

                    Cell datos0 = new Cell() { CellReference = "A" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(sua.Mes.Descripcion) };
                    rowD.Append(datos0);

                    Cell datos1 = new Cell() { CellReference = "B" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.RegistroPatronal) };
                    rowD.Append(datos1);

                    Cell datos2 = new Cell() { CellReference = "C" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.RFCPatrón) };
                    rowD.Append(datos2);

                    Cell datos3 = new Cell() { CellReference = "D" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.NumeroSeguridadSocial) };
                    rowD.Append(datos3);

                    Cell datos4 = new Cell() { CellReference = "E" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.RFCAsegurado) };
                    rowD.Append(datos4);

                    Cell datos5 = new Cell() { CellReference = "F" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.CURP) };
                    rowD.Append(datos5);

                    Cell datos6 = new Cell() { CellReference = "G" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.CreditoInfonavit) };
                    rowD.Append(datos6);

                    Cell datos7 = new Cell() { CellReference = "H" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.FechaInicioCredito == null ? "" : p.FechaInicioCredito.Value.ToString("dd/MM/yyyy")) };
                    rowD.Append(datos7);

                    Cell datos8 = new Cell() { CellReference = "I" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.Nombre) };
                    rowD.Append(datos8);

                    Cell datos9 = new Cell() { CellReference = "J" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.SDI.ToString()) };
                    rowD.Append(datos9);

                    Cell datos10 = new Cell() { CellReference = "K" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.TipoTrabajador) };
                    rowD.Append(datos10);

                    Cell datos11 = new Cell() { CellReference = "L" + filaA.ToString(), StyleIndex = (UInt32Value)1U, DataType = CellValues.String, CellValue = new CellValue(p.TipoJornada) };
                    rowD.Append(datos11);

                    Cell datos12 = new Cell() { CellReference = "M" + filaA.ToString(), StyleIndex = (UInt32Value)4U, DataType = CellValues.Number, CellValue = new CellValue(p.DiasMes.ToString()) };
                    rowD.Append(datos12);

                    Cell datos13 = new Cell() { CellReference = "N" + filaA.ToString(), StyleIndex = (UInt32Value)4U, DataType = CellValues.Number, CellValue = new CellValue(p.DiasIncapacidad.ToString()) };
                    rowD.Append(datos13);

                    Cell datos14 = new Cell() { CellReference = "O" + filaA.ToString(), StyleIndex = (UInt32Value)4U, DataType = CellValues.Number, CellValue = new CellValue(p.Ausentismos) };
                    rowD.Append(datos14);

                    Cell datos15 = new Cell() { CellReference = "P" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.CuotaFija.ToString()) };
                    rowD.Append(datos15);

                    Cell datos16 = new Cell() { CellReference = "Q" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.Excedente.ToString()) };
                    rowD.Append(datos16);

                    Cell datos17 = new Cell() { CellReference = "R" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.PrestacionesenDinero.ToString()) };
                    rowD.Append(datos17);

                    Cell datos18 = new Cell() { CellReference = "S" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.GastosMédicosPensionados.ToString()) };
                    rowD.Append(datos18);

                    Cell datos19 = new Cell() { CellReference = "T" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.RiesgoTrabajo.ToString()) };
                    rowD.Append(datos19);

                    Cell datos20 = new Cell() { CellReference = "U" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.InvalidezyVida.ToString()) };
                    rowD.Append(datos20);

                    Cell datos21 = new Cell() { CellReference = "V" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.Guarderias.ToString()) };
                    rowD.Append(datos21);

                    Cell datos22 = new Cell() { CellReference = "W" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.ActualizacionyRecargos.ToString()) };
                    rowD.Append(datos22);

                    Cell datos23 = new Cell() { CellReference = "X" + filaA.ToString(), StyleIndex = (UInt32Value)4U, DataType = CellValues.Number, CellValue = new CellValue(p.DiasBimestre.ToString()) };
                    rowD.Append(datos23);

                    Cell datos24 = new Cell() { CellReference = "Y" + filaA.ToString(), StyleIndex = (UInt32Value)4U, DataType = CellValues.Number, CellValue = new CellValue(p.IncapacidadesBimestre.ToString()) };
                    rowD.Append(datos24);

                    Cell datos25 = new Cell() { CellReference = "Z" + filaA.ToString(), StyleIndex = (UInt32Value)4U, DataType = CellValues.Number, CellValue = new CellValue(p.AusentismoBimestre.ToString()) };
                    rowD.Append(datos25);

                    Cell datos26 = new Cell() { CellReference = "AA" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.RetiroPatronal.ToString()) };
                    rowD.Append(datos26);

                    Cell datos27 = new Cell() { CellReference = "AB" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.ActualizacionRecargosBimestral.ToString()) };
                    rowD.Append(datos27);

                    Cell datos28 = new Cell() { CellReference = "AC" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.CesantiayVejezPatronal.ToString()) };
                    rowD.Append(datos28);

                    Cell datos29 = new Cell() { CellReference = "AD" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.CesantiayVejezTrabajador.ToString()) };
                    rowD.Append(datos29);

                    Cell datos30 = new Cell() { CellReference = "AE" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.ActualizacionyRecargosBimestral.ToString()) };
                    rowD.Append(datos30);

                    Cell datos31 = new Cell() { CellReference = "AF" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.AportaciónVoluntaria.ToString()) };
                    rowD.Append(datos31);

                    Cell datos32 = new Cell() { CellReference = "AG" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.Aportación.ToString()) };
                    rowD.Append(datos32);

                    Cell datos33 = new Cell() { CellReference = "AH" + filaA.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.Number, CellValue = new CellValue(p.Amortización.ToString()) };
                    rowD.Append(datos33);
                    sheetData1.Append(rowD);
                    uc = "AH" + filaA;
                    filaA++;
                }
            return sheetData1;
        }

        private void DatosS(List<Subtotal> data, WorksheetPart worksheetPart4)
        {
            Worksheet worksheet4 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac xr xr2 xr3" } };
            worksheet4.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            worksheet4.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            worksheet4.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
            worksheet4.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            worksheet4.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            worksheet4.AddNamespaceDeclaration("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
            worksheet4.SetAttribute(new OpenXmlAttribute("xr", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "{9670C1E1-FE60-4C51-8CD0-252CE389A2F6}"));

            // ✅ Ajusta dimensión al rango real (A..Z)
            SheetDimension sheetDimension4 = new SheetDimension() { Reference = "A1:Z1" };

            SheetViews sheetViews4 = new SheetViews();
            sheetViews4.Append(new SheetView() { WorkbookViewId = 0U });

            SheetFormatProperties sheetFormatProperties4 = new SheetFormatProperties() { BaseColumnWidth = 10U, DefaultRowHeight = 15D, DyDescent = 0.25D };

            Columns columns4 = new Columns();
            columns4.Append(new Column() { Min = 1U, Max = 1U, Width = 7.86D, BestFit = true, CustomWidth = true });
            columns4.Append(new Column() { Min = 2U, Max = 2U, Width = 18.31D, BestFit = true, CustomWidth = true });
            columns4.Append(new Column() { Min = 3U, Max = 3U, Width = 13.86D, BestFit = true, CustomWidth = true });
            columns4.Append(new Column() { Min = 4U, Max = 4U, Width = 8.71D, BestFit = true, CustomWidth = true });

            for (UInt32 i = 5U; i < 22U; i++)
            {
                columns4.Append(new Column() { Min = i, Max = i, Width = 18.29D, BestFit = true, CustomWidth = true });
            }

            // Si tienes más columnas configuradas, déjalas. Aquí no es obligatorio.

            SheetData sheetData4 = new SheetData();

            UInt32Value filaS = 1U;

            // ========================
            // HEADER (StyleIndex 2U)
            // ========================
            Row headerRow = new Row() { RowIndex = filaS };

            headerRow.Append(MkCell("A", filaS, 2U, "Mes"));
            headerRow.Append(MkCell("B", filaS, 2U, "RegistroPatronal"));
            headerRow.Append(MkCell("C", filaS, 2U, "RFC"));
            headerRow.Append(MkCell("D", filaS, 2U, "Folio SUA"));
            headerRow.Append(MkCell("E", filaS, 2U, "Cuota Fija"));
            headerRow.Append(MkCell("F", filaS, 2U, "Excedente"));
            headerRow.Append(MkCell("G", filaS, 2U, "Prestaciones en Dinero"));
            headerRow.Append(MkCell("H", filaS, 2U, "Gastos Médicos Pensionados"));
            headerRow.Append(MkCell("I", filaS, 2U, "Riesgo de Trabajo"));
            headerRow.Append(MkCell("J", filaS, 2U, "Invalidez y Vida"));
            headerRow.Append(MkCell("K", filaS, 2U, "Guarderías"));
            headerRow.Append(MkCell("L", filaS, 2U, "SubTotal IMSS"));
            headerRow.Append(MkCell("M", filaS, 2U, "Actualizacion IMSS"));
            headerRow.Append(MkCell("N", filaS, 2U, "Recargos IMSS"));
            headerRow.Append(MkCell("O", filaS, 2U, "Retiro"));
            headerRow.Append(MkCell("P", filaS, 2U, "Cesantia y Vejez"));
            headerRow.Append(MkCell("Q", filaS, 2U, "Subtotal RCV"));
            headerRow.Append(MkCell("R", filaS, 2U, "Actualización RCV"));
            headerRow.Append(MkCell("S", filaS, 2U, "Recargos RCV"));
            headerRow.Append(MkCell("T", filaS, 2U, "Aportacion Voluntaria"));
            headerRow.Append(MkCell("U", filaS, 2U, "Aportación sin Crédito"));
            headerRow.Append(MkCell("V", filaS, 2U, "Aportación con Crédito"));
            headerRow.Append(MkCell("W", filaS, 2U, "Amortización"));
            headerRow.Append(MkCell("X", filaS, 2U, "Actualización INFONAVIT"));
            headerRow.Append(MkCell("Y", filaS, 2U, "Recargos INFONAVIT"));
            headerRow.Append(MkCell("Z", filaS, 2U, "Multas"));

            sheetData4.Append(headerRow);
            filaS++;

            // ========================
            // DATA
            // ========================
            foreach (Subtotal p in data.OrderBy(x => x.RegistroPatronal).ThenBy(x => x.Mes))
            {
                Row rowD = new Row() { RowIndex = filaS, Height = 28U, CustomHeight = true };

                // Texto con borde -> 1U
                rowD.Append(MkCell("A", filaS, 1U, p.Mes ?? ""));
                rowD.Append(MkCell("B", filaS, 1U, p.RegistroPatronal ?? ""));
                rowD.Append(MkCell("C", filaS, 1U, p.RFC ?? ""));
                rowD.Append(MkCell("D", filaS, 1U, p.FolioSUA ?? ""));

                // Importes -> 4U (Moneda) + Number + InvariantCulture
                rowD.Append(MkNum("E", filaS, 4U, p.CuotaFija));
                rowD.Append(MkNum("F", filaS, 4U, p.Excedente));
                rowD.Append(MkNum("G", filaS, 4U, p.PrestacionesenDinero));
                rowD.Append(MkNum("H", filaS, 4U, p.GastosMedicosPensionados));
                rowD.Append(MkNum("I", filaS, 4U, p.RiesgodeTrabajo));
                rowD.Append(MkNum("J", filaS, 4U, p.InvalidezyVida));
                rowD.Append(MkNum("K", filaS, 4U, p.Guarderias));
                rowD.Append(MkNum("L", filaS, 4U, p.SubTotalIMSS));
                rowD.Append(MkNum("M", filaS, 4U, p.ActualizacionIMSS));
                rowD.Append(MkNum("N", filaS, 4U, p.RecargosIMSS));
                rowD.Append(MkNum("O", filaS, 4U, p.Retiro));
                rowD.Append(MkNum("P", filaS, 4U, p.CesantiayVejez));
                rowD.Append(MkNum("Q", filaS, 4U, p.SubtotalRCV));
                rowD.Append(MkNum("R", filaS, 4U, p.ActualizacionRCV));
                rowD.Append(MkNum("S", filaS, 4U, p.RecargosRCV));
                rowD.Append(MkNum("T", filaS, 4U, p.AportacionVoluntaria));
                rowD.Append(MkNum("U", filaS, 4U, p.AportacionsinCredito));
                rowD.Append(MkNum("V", filaS, 4U, p.AportacionconCredito));
                rowD.Append(MkNum("W", filaS, 4U, p.Amortizacion));
                rowD.Append(MkNum("X", filaS, 4U, p.ActInfonavit));
                rowD.Append(MkNum("Y", filaS, 4U, p.RecargosInfonavit));
                rowD.Append(MkNum("Z", filaS, 4U, p.Multas));

                sheetData4.Append(rowD);
                filaS++;
            }

            PageMargins pageMargins4 = new PageMargins() { Left = 0.7D, Right = 0.7D, Top = 0.75D, Bottom = 0.75D, Header = 0.3D, Footer = 0.3D };

            worksheet4.Append(sheetDimension4);
            worksheet4.Append(sheetViews4);
            worksheet4.Append(sheetFormatProperties4);
            worksheet4.Append(columns4);
            worksheet4.Append(sheetData4);
            worksheet4.Append(pageMargins4);

            worksheetPart4.Worksheet = worksheet4;
        }


        // Helpers
        private static Cell MkCell(string col, UInt32Value row, uint styleIndex, string text)
        {
            return new Cell()
            {
                CellReference = col + row,
                StyleIndex = styleIndex,
                DataType = CellValues.String,
                CellValue = new CellValue(text ?? "")
            };
        }

        // Acepta string/decimal/double/etc; si viene vacío o null lo deja vacío.
        // Si tus propiedades ya son decimal? cambia el parsing y listo.
        private static Cell MkNum(string col, UInt32Value row, uint styleIndex, object value)
        {
            if (value == null) // vacío
            {
                return new Cell()
                {
                    CellReference = col + row,
                    StyleIndex = styleIndex,
                    DataType = CellValues.String,
                    CellValue = new CellValue("")
                };
            }

            // Si viene string, intenta parsear con cultura MX/Invariant
            if (value is string s)
            {
                if (string.IsNullOrWhiteSpace(s))
                {
                    return new Cell()
                    {
                        CellReference = col + row,
                        StyleIndex = styleIndex,
                        DataType = CellValues.String,
                        CellValue = new CellValue("")
                    };
                }

                // intenta decimal con ambas culturas
                if (decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var d) ||
                    decimal.TryParse(s, NumberStyles.Any, new CultureInfo("es-MX"), out d))
                {
                    return new Cell()
                    {
                        CellReference = col + row,
                        StyleIndex = styleIndex,
                        DataType = CellValues.Number,
                        CellValue = new CellValue(d.ToString(CultureInfo.InvariantCulture))
                    };
                }

                // si no se puede, lo deja como texto
                return new Cell()
                {
                    CellReference = col + row,
                    StyleIndex = 1U,
                    DataType = CellValues.String,
                    CellValue = new CellValue(s)
                };
            }

            // numérico directo
            decimal dec = Convert.ToDecimal(value, CultureInfo.InvariantCulture);
            return new Cell()
            {
                CellReference = col + row,
                StyleIndex = styleIndex,
                DataType = CellValues.Number,
                CellValue = new CellValue(dec.ToString(CultureInfo.InvariantCulture))
            };
        }
        private SheetData DatosS(List<SUA> data, ref string uc)
        {
            SheetData sheetData1 = new SheetData();

            UInt32Value filaS = 1;

            Row row = new Row() { RowIndex = filaS };
            Cell header0 = new Cell() { CellReference = "A" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Mes") };
            row.Append(header0);
            Cell header1 = new Cell() { CellReference = "B" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("RegistroPatronal") };
            row.Append(header1);
            Cell header2 = new Cell() { CellReference = "C" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("RFC") };
            row.Append(header2);
            Cell header3 = new Cell() { CellReference = "D" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Folio SUA") };
            row.Append(header3);
            Cell header4 = new Cell() { CellReference = "E" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cuota Fija") };
            row.Append(header4);
            Cell header5 = new Cell() { CellReference = "F" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Excedente") };
            row.Append(header5);
            Cell header6 = new Cell() { CellReference = "G" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Prestaciones en Dinero") };
            row.Append(header6);
            Cell header7 = new Cell() { CellReference = "H" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Gastos Médicos Pensionados") };
            row.Append(header7);
            Cell header8 = new Cell() { CellReference = "I" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Riesgo de Trabajo") };
            row.Append(header8);
            Cell header9 = new Cell() { CellReference = "J" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Invalidez y Vida") };
            row.Append(header9);
            Cell header10 = new Cell() { CellReference = "K" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Guarderías") };
            row.Append(header10);
            Cell header11 = new Cell() { CellReference = "L" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("SubTotal IMSS") };
            row.Append(header11);
            Cell header12 = new Cell() { CellReference = "M" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualizacion IMSS") };
            row.Append(header12);
            Cell header13 = new Cell() { CellReference = "N" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Recargos IMSS") };
            row.Append(header13);
            Cell header14 = new Cell() { CellReference = "O" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Retiro") };
            row.Append(header14);
            Cell header15 = new Cell() { CellReference = "P" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cesantia y Vejez") };
            row.Append(header15);
            Cell header16 = new Cell() { CellReference = "Q" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Subtotal RCV") };
            row.Append(header16);
            Cell header17 = new Cell() { CellReference = "R" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización RCV") };
            row.Append(header17);
            Cell header18 = new Cell() { CellReference = "S" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Recargos RCV") };
            row.Append(header18);
            Cell header19 = new Cell() { CellReference = "T" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportacion Voluntaria") };
            row.Append(header19);
            Cell header20 = new Cell() { CellReference = "U" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportación sin Crédito") };
            row.Append(header20);
            Cell header21 = new Cell() { CellReference = "V" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportación con Crédito") };
            row.Append(header21);
            Cell header22 = new Cell() { CellReference = "W" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Amortización") };
            row.Append(header22);
            Cell header23 = new Cell() { CellReference = "X" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización INFONAVIT") };
            row.Append(header23);
            Cell header24 = new Cell() { CellReference = "Y" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Recargos INFONAVIT") };
            row.Append(header24);
            Cell header25 = new Cell() { CellReference = "Z" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Multas") };
            row.Append(header25);

            sheetData1.Append(row);
            filaS++;

            foreach (SUA sua in data)
            {
                foreach (Subtotal p in sua.Subtotales.OrderBy(x => x.RegistroPatronal).ThenBy(x => x.Mes))
                {

                    Row rowD = new Row() { RowIndex = filaS };

                    Cell datos2 = new Cell() { CellReference = "A" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.Mes) };
                    rowD.Append(datos2);
                    Cell datos0 = new Cell() { CellReference = "B" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.RegistroPatronal) };
                    rowD.Append(datos0);
                    Cell datos1 = new Cell() { CellReference = "C" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.RFC) };
                    rowD.Append(datos1);
                    Cell datos3 = new Cell() { CellReference = "D" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.FolioSUA) };
                    rowD.Append(datos3);
                    Cell datos4 = new Cell() { CellReference = "E" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.CuotaFija) };
                    rowD.Append(datos4);
                    Cell datos5 = new Cell() { CellReference = "F" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.Excedente) };
                    rowD.Append(datos5);
                    Cell datos6 = new Cell() { CellReference = "G" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.PrestacionesenDinero) };
                    rowD.Append(datos6);
                    Cell datos7 = new Cell() { CellReference = "H" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.GastosMedicosPensionados) };
                    rowD.Append(datos7);
                    Cell datos8 = new Cell() { CellReference = "J" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.RiesgodeTrabajo) };
                    rowD.Append(datos8);
                    Cell datos9 = new Cell() { CellReference = "K" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.InvalidezyVida) };
                    rowD.Append(datos9);
                    Cell datos10 = new Cell() { CellReference = "L" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.Guarderias) };
                    rowD.Append(datos10);
                    Cell datos11 = new Cell() { CellReference = "M" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.SubTotalIMSS) };
                    rowD.Append(datos11);
                    Cell datos12 = new Cell() { CellReference = "N" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.ActualizacionIMSS) };
                    rowD.Append(datos12);
                    Cell datos13 = new Cell() { CellReference = "O" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.RecargosIMSS) };
                    rowD.Append(datos13);
                    Cell datos14 = new Cell() { CellReference = "P" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.Retiro) };
                    rowD.Append(datos14);
                    Cell datos15 = new Cell() { CellReference = "Q" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.CesantiayVejez) };
                    rowD.Append(datos15);
                    Cell datos16 = new Cell() { CellReference = "R" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.SubtotalRCV) };
                    rowD.Append(datos16);
                    Cell datos17 = new Cell() { CellReference = "S" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.ActualizacionRCV) };
                    rowD.Append(datos17);
                    Cell datos18 = new Cell() { CellReference = "T" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.RecargosRCV) };
                    rowD.Append(datos18);
                    Cell datos19 = new Cell() { CellReference = "U" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.AportacionVoluntaria) };
                    rowD.Append(datos19);
                    Cell datos20 = new Cell() { CellReference = "V" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.AportacionsinCredito) };
                    rowD.Append(datos20);
                    Cell datos21 = new Cell() { CellReference = "W" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.AportacionconCredito) };
                    rowD.Append(datos21);
                    Cell datos22 = new Cell() { CellReference = "X" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.Amortizacion) };
                    rowD.Append(datos22);
                    Cell datos23 = new Cell() { CellReference = "Y" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.ActInfonavit) };
                    rowD.Append(datos23);
                    Cell datos24 = new Cell() { CellReference = "Z" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.RecargosInfonavit) };
                    rowD.Append(datos24);
                    Cell datos25 = new Cell() { CellReference = "AA" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.Multas) };
                    rowD.Append(datos25);

                    sheetData1.Append(rowD);
                    uc = "AB" + filaS;
                    filaS++;
                }
            }
            return sheetData1;
        }

        private void DatosT(List<Total> data, WorksheetPart worksheetPart5)
        {
            Worksheet worksheet5 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac xr xr2 xr3" } };
            worksheet5.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            worksheet5.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            worksheet5.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
            worksheet5.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
            worksheet5.AddNamespaceDeclaration("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
            worksheet5.AddNamespaceDeclaration("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
            worksheet5.SetAttribute(new OpenXmlAttribute("xr", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "{525A72A5-306D-4DC0-A9EA-7E764FCCFA0A}"));

            // ✅ Rango real: A..J (header)
            SheetDimension sheetDimension5 = new SheetDimension() { Reference = "A1:J1" };

            SheetViews sheetViews5 = new SheetViews();
            sheetViews5.Append(new SheetView() { WorkbookViewId = 0U });

            SheetFormatProperties sheetFormatProperties5 = new SheetFormatProperties()
            {
                BaseColumnWidth = 10U,
                DefaultRowHeight = 15D,
                DyDescent = 0.25D
            };

            Columns columns = new Columns();
            columns.Append(new Column() { Min = 1U, Max = 1U, Width = 8.29D, BestFit = true, CustomWidth = false }); // A
            columns.Append(new Column() { Min = 2U, Max = 2U, Width = 12.71D, BestFit = true, CustomWidth = false }); // B
            columns.Append(new Column() { Min = 3U, Max = 3U, Width = 14.86D, BestFit = true, CustomWidth = false }); // C
            columns.Append(new Column() { Min = 4U, Max = 4U, Width = 7.86D, BestFit = true, CustomWidth = false });  // D
            columns.Append(new Column() { Min = 5U, Max = 5U, Width = 11.86D, BestFit = true, CustomWidth = false }); // E
            columns.Append(new Column() { Min = 6U, Max = 6U, Width = 9D, BestFit = true, CustomWidth = false }); // F
            columns.Append(new Column() { Min = 7U, Max = 7U, Width = 17.29D, BestFit = true, CustomWidth = false });  // G
            columns.Append(new Column() { Min = 8U, Max = 8U, Width = 17.29D, BestFit = true, CustomWidth = false }); // H
            columns.Append(new Column() { Min = 9U, Max = 9U, Width = 17.29D, BestFit = true, CustomWidth = false });  // I
            columns.Append(new Column() { Min = 10U, Max = 10U, Width = 17.29D, BestFit = true, CustomWidth = false }); // J

            SheetData sheetData = new SheetData();

            UInt32Value fila = 1U;

            // ========================
            // HEADER (2U)
            // ========================
            Row header = new Row() { RowIndex = fila };

            header.Append(MkCell("A", fila, 2U, "Mes"));
            header.Append(MkCell("B", fila, 2U, "RP"));
            header.Append(MkCell("C", fila, 2U, "RFC"));
            header.Append(MkCell("D", fila, 2U, "Folio SUA"));
            header.Append(MkCell("E", fila, 2U, "Fecha pago"));
            header.Append(MkCell("F", fila, 2U, "NoDisco"));
            header.Append(MkCell("G", fila, 2U, "SubtotalIMSS"));
            header.Append(MkCell("H", fila, 2U, "Subtotal RCV"));
            header.Append(MkCell("I", fila, 2U, "Aportacion sin credito"));
            header.Append(MkCell("J", fila, 2U, "Aportacion con credito y amortizacion"));

            sheetData.Append(header);
            fila++;

            foreach (Total p in data.OrderBy(x => x.RegistroPatronal).ThenBy(x => x.Mes))
            {
                Row rowD = new Row() { RowIndex = fila };

                // Texto con borde (1U)
                rowD.Append(MkCell("A", fila, 1U, p.Mes ?? ""));
                rowD.Append(MkCell("B", fila, 1U, p.RegistroPatronal ?? ""));
                rowD.Append(MkCell("C", fila, 1U, p.RFC ?? ""));
                rowD.Append(MkCell("D", fila, 1U, p.FolioSUA ?? ""));

                // Fecha pago -> 7U (fecha) como Number/OADate
                rowD.Append(MkDate("E", fila, 7U, p.FechaPago));

                rowD.Append(MkCell("F", fila, 1U, p.NoDisco ?? ""));

                // Importes -> 4U (moneda). Si no quieres $, usa 6U.
                rowD.Append(MkNum("G", fila, 4U, p.SubTotalIMSS));
                rowD.Append(MkNum("H", fila, 4U, p.SubTotalRCV));
                rowD.Append(MkNum("I", fila, 4U, p.Aportacionsincredito));
                rowD.Append(MkNum("J", fila, 4U, p.AportacionconcreditoyAmort));

                sheetData.Append(rowD);
                fila++;
            }

            PageMargins pageMargins5 = new PageMargins()
            {
                Left = 0.7D,
                Right = 0.7D,
                Top = 0.75D,
                Bottom = 0.75D,
                Header = 0.3D,
                Footer = 0.3D
            };

            worksheet5.Append(sheetDimension5);
            worksheet5.Append(sheetViews5);
            worksheet5.Append(sheetFormatProperties5);
            worksheet5.Append(columns);
            worksheet5.Append(sheetData);
            worksheet5.Append(pageMargins5);

            worksheetPart5.Worksheet = worksheet5;
        }
        // Acepta DateTime?, DateTime o string (dd/MM/yyyy, yyyy-MM-dd, etc.)
        private static Cell MkDate(string col, UInt32Value row, uint styleIndex, object value)
        {
            // vacío
            if (value == null)
                return MkCell(col, row, 1U, "");

            // DateTime directo
            if (value is DateTime dt)
            {
                return new Cell()
                {
                    CellReference = col + row,
                    StyleIndex = styleIndex,
                    DataType = CellValues.Number,
                    CellValue = new CellValue(
                        dt.ToOADate().ToString(System.Globalization.CultureInfo.InvariantCulture)
                    )
                };
            }

            // string (dd/MM/yyyy, yyyy-MM-dd, etc.)
            if (value is string s)
            {
                if (string.IsNullOrWhiteSpace(s))
                    return MkCell(col, row, 1U, "");

                if (DateTime.TryParse(
                        s,
                        new System.Globalization.CultureInfo("es-MX"),
                        System.Globalization.DateTimeStyles.None,
                        out var dt2
                    ) ||
                    DateTime.TryParse(
                        s,
                        System.Globalization.CultureInfo.InvariantCulture,
                        System.Globalization.DateTimeStyles.None,
                        out dt2
                    ))
                {
                    return new Cell()
                    {
                        CellReference = col + row,
                        StyleIndex = styleIndex,
                        DataType = CellValues.Number,
                        CellValue = new CellValue(
                            dt2.ToOADate().ToString(System.Globalization.CultureInfo.InvariantCulture)
                        )
                    };
                }

                // si no parsea, lo dejamos como texto
                return MkCell(col, row, 1U, s);
            }

            // fallback
            return MkCell(col, row, 1U, value.ToString());
        }

        private SheetData DatosT(List<SUA> data, ref string uc)
        {
            SheetData sheetData1 = new SheetData();

            UInt32Value filaS = 1;

            Row row = new Row() { RowIndex = filaS };

            Cell header0 = new Cell() { CellReference = "A" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Mes") };
            row.Append(header0);

            Cell header1 = new Cell() { CellReference = "B" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Registro Patronal") };
            row.Append(header1);

            Cell header2 = new Cell() { CellReference = "C" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("RFC") };
            row.Append(header2);

            Cell header3 = new Cell() { CellReference = "D" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Folio SUA") };
            row.Append(header3);

            Cell header4 = new Cell() { CellReference = "E" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Factor Actualización") };
            row.Append(header4);

            Cell header5 = new Cell() { CellReference = "F" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Factor Recargos") };
            row.Append(header5);

            Cell header6 = new Cell() { CellReference = "G" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("CuotaFija") };
            row.Append(header6);

            Cell header7 = new Cell() { CellReference = "H" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Excedente") };
            row.Append(header7);

            Cell header8 = new Cell() { CellReference = "I" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Prestaciones en dinero") };
            row.Append(header8);

            Cell header9 = new Cell() { CellReference = "J" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Gastos Médicos Pensionados") };
            row.Append(header9);

            Cell header10 = new Cell() { CellReference = "K" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Riesgo de Trabajo") };
            row.Append(header10);

            Cell header11 = new Cell() { CellReference = "L" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Invalidez y Vida") };
            row.Append(header11);

            Cell header12 = new Cell() { CellReference = "M" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Guarderías") };
            row.Append(header12);
            Cell header13 = new Cell() { CellReference = "N" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Subtotal IMSS") };
            row.Append(header13);

            Cell header14 = new Cell() { CellReference = "O" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización IMSS") };
            row.Append(header14);

            Cell header15 = new Cell() { CellReference = "P" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Recargos IMSS") };
            row.Append(header15);


            Cell header16 = new Cell() { CellReference = "Q" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Retiro") };
            row.Append(header16);


            Cell header17 = new Cell() { CellReference = "R" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Cesantia y vejéz") };
            row.Append(header17);

            Cell header18 = new Cell() { CellReference = "S" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Subtotal RCV") };
            row.Append(header18);


            Cell header19 = new Cell() { CellReference = "T" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Actualización RCV") };
            row.Append(header19);

            Cell header20 = new Cell() { CellReference = "U" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Recargos RCV") };
            row.Append(header20);

            Cell header21 = new Cell() { CellReference = "V" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportación Voluntaria") };
            row.Append(header21);

            Cell header22 = new Cell() { CellReference = "W" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportación sin credito") };
            row.Append(header22);

            Cell header23 = new Cell() { CellReference = "X" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Aportación con credito") };
            row.Append(header23);

            Cell header24 = new Cell() { CellReference = "Y" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Amortización") };
            row.Append(header24);

            Cell header25 = new Cell() { CellReference = "Z" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Amortización") };
            row.Append(header25);

            Cell header26 = new Cell() { CellReference = "AA" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Recargos INFONAVIT ") };
            row.Append(header26);

            Cell header27 = new Cell() { CellReference = "AB" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue("Multas") };
            row.Append(header27);

            sheetData1.Append(row);
            filaS++;

            foreach (SUA sua in data)
            {
                foreach (Total p in sua.Totales.OrderBy(x => x.RegistroPatronal).ThenBy(x => x.Mes))
                {

                    Row rowD = new Row() { RowIndex = filaS };
                    Cell datos0 = new Cell() { CellReference = "A" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.Mes) };
                    rowD.Append(datos0);
                    Cell datos1 = new Cell() { CellReference = "B" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.RegistroPatronal) };

                    rowD.Append(datos1);
                    Cell datos2 = new Cell() { CellReference = "C" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.RFC) };
                    rowD.Append(datos2);
                    Cell datos3 = new Cell() { CellReference = "D" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.FolioSUA) };
                    rowD.Append(datos3);

                    Cell datos4 = new Cell() { CellReference = "E" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.FechaPago) };
                    rowD.Append(datos4);
                    Cell datos5 = new Cell() { CellReference = "F" + filaS.ToString(), StyleIndex = (UInt32Value)2U, DataType = CellValues.String, CellValue = new CellValue(p.NoDisco) };
                    rowD.Append(datos5);

                    Cell datos6 = new Cell() { CellReference = "G" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.SubTotalIMSS) };
                    rowD.Append(datos6);
                    Cell datos7 = new Cell() { CellReference = "H" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.SubTotalRCV) };
                    rowD.Append(datos7);
                    Cell datos8 = new Cell() { CellReference = "I" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.Aportacionsincredito) };
                    rowD.Append(datos8);
                    Cell datos9 = new Cell() { CellReference = "J" + filaS.ToString(), StyleIndex = (UInt32Value)3U, DataType = CellValues.String, CellValue = new CellValue(p.AportacionconcreditoyAmort) };
                    rowD.Append(datos9);

                    sheetData1.Append(rowD);
                    uc = "AB" + filaS;
                    filaS++;
                }
            }
            return sheetData1;
        }

        private void NuevaHoja(WorksheetPart worksheetPart, SheetData sheetData1, Columns columnas, string ultimacelda)
        {
            Worksheet worksheet1 = new Worksheet() { MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac" } };
            worksheet1.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            worksheet1.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            worksheet1.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");

            SheetDimension sheetDimension1 = new SheetDimension() { Reference = "A1:" + ultimacelda };

            SheetViews sheetViews1 = new SheetViews();

            SheetView sheetView1 = new SheetView() { TabSelected = true, WorkbookViewId = (UInt32Value)0U };
            Selection selection1 = new Selection() { ActiveCell = "A1", SequenceOfReferences = new ListValue<StringValue>() { InnerText = "A1" } };

            sheetView1.Append(selection1);

            sheetViews1.Append(sheetView1);
            SheetFormatProperties sheetFormatProperties1 = new SheetFormatProperties() { DefaultRowHeight = 15D, DyDescent = 0.25D };

            PageMargins pageMargins1 = new PageMargins() { Left = 0.7D, Right = 0.7D, Top = 0.75D, Bottom = 0.75D, Header = 0.3D, Footer = 0.3D };
            worksheet1.Append(columnas);

            worksheet1.Append(sheetDimension1);
            worksheet1.Append(sheetViews1);
            worksheet1.Append(sheetFormatProperties1);
            worksheet1.Append(sheetData1);
            worksheet1.Append(pageMargins1);
            worksheetPart.Worksheet = worksheet1;
        }

        private void GenerateWorkbookStylesPartContent(WorkbookStylesPart workbookStylesPart1)
        {
            Stylesheet stylesheet = new Stylesheet()
            {
                MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "x14ac x16r2 xr" }
            };
            stylesheet.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            stylesheet.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
            stylesheet.AddNamespaceDeclaration("x16r2", "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main");
            stylesheet.AddNamespaceDeclaration("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");

            // =========================
            // Number formats (custom)
            // =========================
            // IMPORTANTE: para formatos personalizados usa IDs >= 164
            var numberingFormats = new NumberingFormats() { Count = 3U };

            // Moneda MXN genérica (si quieres $ literal está bien; si quieres símbolo según config regional, se complica)
            var nfCurrency = new NumberingFormat()
            {
                NumberFormatId = 164U,
                FormatCode = "_-\"$\"* #,##0.00_-;\\-\"$\"* #,##0.00_-;_-\"$\"* \"-\"??_-;_-@_-"
            };

            // Entero con separador de miles
            var nfInt = new NumberingFormat()
            {
                NumberFormatId = 165U,
                FormatCode = "#,##0"
            };

            // Decimal 2 sin moneda
            var nfDec2 = new NumberingFormat()
            {
                NumberFormatId = 166U,
                FormatCode = "#,##0.00"
            };

            numberingFormats.Append(nfCurrency);
            numberingFormats.Append(nfInt);
            numberingFormats.Append(nfDec2);

            // =========================
            // Fonts
            // =========================
            var fonts = new Fonts() { Count = 3U, KnownFonts = true };

            // 0: Normal (Segoe UI)
            var fontNormal = new Font(
                new FontSize() { Val = 10.5D },
                new Color() { Theme = 1U },
                new FontName() { Val = "Segoe UI" },
                new FontFamilyNumbering() { Val = 2 },
                new FontScheme() { Val = FontSchemeValues.Minor }
            );

            // 1: Header (bold, white)
            var fontHeader = new Font(
                new Bold(),
                new FontSize() { Val = 11D },
                new Color() { Rgb = "FFFFFFFF" }, // white
                new FontName() { Val = "Segoe UI" },
                new FontFamilyNumbering() { Val = 2 }
            );

            // 2: Emphasis (bold)
            var fontEmphasis = new Font(
                new Bold(),
                new FontSize() { Val = 10.5D },
                new Color() { Theme = 1U },
                new FontName() { Val = "Segoe UI" },
                new FontFamilyNumbering() { Val = 2 }
            );

            fonts.AppendChild(fontNormal);
            fonts.AppendChild(fontHeader);
            fonts.AppendChild(fontEmphasis);

            // =========================
            // Fills (colores)
            // =========================
            // 0 none, 1 gray125 (obligatorios)
            var fills = new Fills() { Count = 7U };

            fills.Append(new Fill(new PatternFill() { PatternType = PatternValues.None }));     // 0
            fills.AppendChild(new Fill(new PatternFill() { PatternType = PatternValues.Gray125 })); // 1

            // 2: Header dark
            fills.AppendChild(MakeSolidFill("FF1F2937")); // gris/azul oscuro (tipo Tailwind gray-800)

            // 3: Header soft
            fills.AppendChild(MakeSolidFill("FFE5E7EB")); // gris claro (gray-200)

            // 4: Row zebra A
            fills.AppendChild(MakeSolidFill("FFF9FAFB")); // casi blanco

            // 5: Row zebra B
            fills.AppendChild(MakeSolidFill("FFFFFFFF")); // blanco

            // 6: Negative (soft red)
            fills.AppendChild(MakeSolidFill("FFFEE2E2")); // rojo suave

            // =========================
            // Borders
            // =========================
            var borders = new Borders() { Count = 2U };

            // 0: no border
            borders.AppendChild(new Border(
                new LeftBorder(),
                new RightBorder(),
                new TopBorder(),
                new BottomBorder(),
                new DiagonalBorder()
            ));

            // 1: thin border
            var thinColor1 = new Color() { Rgb = "FFD1D5DB" };
            var thinColor2 = new Color() { Rgb = "FFD1D5DB" };
            var thinColor3 = new Color() { Rgb = "FFD1D5DB" };
            var thinColor4 = new Color() { Rgb = "FFD1D5DB" }; // gris suave
            borders.AppendChild(new Border(
                    new LeftBorder() { Style = BorderStyleValues.Thin, Color = thinColor1 },
                    new RightBorder() { Style = BorderStyleValues.Thin, Color = thinColor2 },
                    new TopBorder() { Style = BorderStyleValues.Thin, Color = thinColor3 },
                    new BottomBorder() { Style = BorderStyleValues.Thin, Color = thinColor4 },
                    new DiagonalBorder()
                ));

            // =========================
            // CellStyleFormats (1)
            // =========================
            var cellStyleFormats = new CellStyleFormats() { Count = 1U };
            cellStyleFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 0U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 0U
            });

            // =========================
            // CellFormats (LOS QUE USAS CON StyleIndex)
            // =========================
            var cellFormats = new CellFormats() { Count = 9U };

            // 0) Normal (no border)
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 0U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 0U,
                FormatId = 0U
            });

            // 1) Text + border (general para celdas)
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 0U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 1U,
                FormatId = 0U,
                ApplyBorder = true,
                Alignment = new Alignment() { Vertical = VerticalAlignmentValues.Center, WrapText = true }
            });

            // 2) Header dark (bold white, center, wrap)
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 0U,
                FontId = 1U,
                FillId = 2U,
                BorderId = 1U,
                FormatId = 0U,
                ApplyFont = true,
                ApplyFill = true,
                ApplyBorder = true,
                Alignment = new Alignment()
                {
                    Horizontal = HorizontalAlignmentValues.Center,
                    Vertical = VerticalAlignmentValues.Center,
                    WrapText = true
                }
            });

            // 3) Header soft (bold dark, center, wrap)
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 0U,
                FontId = 2U,
                FillId = 3U,
                BorderId = 1U,
                FormatId = 0U,
                ApplyFont = true,
                ApplyFill = true,
                ApplyBorder = true,
                Alignment = new Alignment()
                {
                    Horizontal = HorizontalAlignmentValues.Center,
                    Vertical = VerticalAlignmentValues.Center,
                    WrapText = true
                }
            });

            // 4) Currency ($) + border
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 164U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 1U,
                FormatId = 0U,
                ApplyNumberFormat = true,
                ApplyBorder = true,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Right, Vertical = VerticalAlignmentValues.Center }
            });

            // 5) Integer (#,##0) + border
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 165U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 1U,
                FormatId = 0U,
                ApplyNumberFormat = true,
                ApplyBorder = true,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Right, Vertical = VerticalAlignmentValues.Center }
            });

            // 6) Decimal 2 (#,##0.00) + border
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 166U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 1U,
                FormatId = 0U,
                ApplyNumberFormat = true,
                ApplyBorder = true,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Right, Vertical = VerticalAlignmentValues.Center }
            });

            // 7) Date + border (dd/mm/yyyy)
            // OJO: 14U es "m/d/yyyy" típico; si quieres fijo dd/mm/yyyy, mejor custom.
            // Aquí lo dejo custom para MX:
            // Usa otro NumberFormatId >= 167
            // Para no crecer mucho, lo hago builtin 14U; si quieres fijo dd/mm/yyyy te lo ajusto.
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 14U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 1U,
                FormatId = 0U,
                ApplyNumberFormat = true,
                ApplyBorder = true,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center }
            });

            // 8) Negative highlight (soft red fill) + border (general number)
            cellFormats.AppendChild(new CellFormat()
            {
                NumberFormatId = 0U,
                FontId = 0U,
                FillId = 6U,
                BorderId = 1U,
                FormatId = 0U,
                ApplyFill = true,
                ApplyBorder = true,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Right, Vertical = VerticalAlignmentValues.Center }
            });

            // =========================
            // CellStyles
            // =========================
            var cellStyles = new CellStyles() { Count = 1U };
            cellStyles.AppendChild(new CellStyle() { Name = "Normal", FormatId = 0U, BuiltinId = 0U });

            var differentialFormats = new DifferentialFormats() { Count = 0U };
            var tableStyles = new TableStyles()
            {
                Count = 0U,
                DefaultTableStyle = "TableStyleMedium2",
                DefaultPivotStyle = "PivotStyleLight16"
            };

            // Extensions (las dejas como estaban)
            var extList = new StylesheetExtensionList();

            var ext1 = new StylesheetExtension() { Uri = "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}" };
            ext1.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
            ext1.AppendChild(new X14.SlicerStyles() { DefaultSlicerStyle = "SlicerStyleLight1" });

            var ext2 = new StylesheetExtension() { Uri = "{9260A510-F301-46a8-8635-F512D64BE5F5}" };
            ext2.AddNamespaceDeclaration("x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main");
            ext2.AppendChild(new X15.TimelineStyles() { DefaultTimelineStyle = "TimeSlicerStyleLight1" });

            extList.AppendChild(ext1);
            extList.AppendChild(ext2);

            // =========================
            // Build stylesheet
            // =========================
            stylesheet.AppendChild(numberingFormats);
            stylesheet.AppendChild(fonts);
            stylesheet.AppendChild(fills);
            stylesheet.AppendChild(borders);
            stylesheet.AppendChild(cellStyleFormats);
            stylesheet.AppendChild(cellFormats);
            stylesheet.AppendChild(cellStyles);
            stylesheet.AppendChild(differentialFormats);
            stylesheet.AppendChild(tableStyles);
            stylesheet.AppendChild(extList);

            workbookStylesPart1.Stylesheet = stylesheet;
        }

        private static Fill MakeSolidFill(string argb)
        {
            return new Fill(
                new PatternFill(
                    new ForegroundColor() { Rgb = argb },
                    new BackgroundColor() { Indexed = 64U }
                )
                { PatternType = PatternValues.Solid }
            );
        }

        
        /// <summary>
		/// Obtiene el nombre de la columna de excel
		/// </summary>
		/// <param name="columnNumber"></param>
		/// <returns></returns>
		public static string GetColNameFromIndex(int columnNumber)
        {
            int dividend = columnNumber;
            string columnName = String.Empty;
            int modulo;

            while (dividend > 0)
            {
                modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar(65 + modulo).ToString() + columnName;
                dividend = (dividend - modulo) / 26;
            }

            return columnName;
        }

        /// <summary>
        /// Obtiene el tiempo de TimeSpan a Texto
        /// </summary>
        /// <param name="timeSpan"></param>
        /// <returns></returns>
        public static string GetTiempo(TimeSpan timeSpan)
        {
            string sal = "";
            if (timeSpan.Days > 0)
            {
                sal += timeSpan.Days + " Días ";
            }
            if (timeSpan.Hours > 0)
            {
                sal += timeSpan.Hours.ToString("00") + ":";
            }
            else
            {
                sal += "00:";
            }
            if (timeSpan.Minutes > 0)
            {
                sal += timeSpan.Minutes.ToString("00") + ":";
            }
            else
            {
                sal += "00:";
            }
            if (timeSpan.Seconds > 0)
            {
                sal += timeSpan.Seconds.ToString("00");
            }
            else
            {
                sal += "00";
            }
            return "(" + sal + ")";
        }

        public static string GetMoneda(string v)
        {
            return v;
        }
    }
}
