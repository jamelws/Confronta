using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.SUA
{
    public class Error

    {



        public Error(string archivo, string tabla, int fila, int pos, string v, Exception ex)

        {

            Archivo = new FileInfo(archivo);

            Fila = fila;

            switch (tabla)

            {

                case "02":

                    Tabla = "Registro Patronal";

                    switch (pos)

                    {

                        case 1:

                            Campo = "RegistroPatronal";

                            break;

                        case 2:

                            Campo = "RFC";

                            break;

                        case 5:

                            Campo = "FolioDisco";

                            break;

                        case 6:

                            Campo = "Nombre";

                            break;

                        case 7:

                            Campo = "Domicilio";

                            break;

                        case 8:

                            Campo = "EntidadFederativa";

                            break;

                        case 9:

                            Campo = "CP";

                            break;

                        case 10:

                            Campo = "Telefono";

                            break;

                        case 11:

                            Campo = "PrimaRiesgos";

                            break;

                        case 12:

                            Campo = "InicioVigenciaPrimaRiesgos";

                            break;

                        case 13:

                            Campo = "Actividad";

                            break;

                        case 14:

                            Campo = "Delegacion";

                            break;

                        case 15:

                            Campo = "SubDelegacion";

                            break;

                        case 16:

                            Campo = "AreaGeografica";

                            break;

                        case 17:

                            Campo = "DiasCotizados";

                            break;

                        case 18:

                            Campo = "NumeroTrabajadores";

                            break;

                    }

                    break;

                case "03":

                    Tabla = "Asegurado";

                    switch (pos)

                    {

                        case 1:

                            Campo = "RegistroPatronal";

                            break;

                        case 2:

                            Campo = "RFCPatrón";

                            break;

                        case 3:

                            Campo = "NumeroSeguridadSocial";

                            break;

                        case 4:

                            Campo = "RFCAsegurado";

                            break;

                        case 5:

                            Campo = "CURP";

                            break;

                        case 6:

                            Campo = "CreditoInfonavit";

                            break;

                        case 7:

                            Campo = "FechaInicioCredito";

                            break;

                        case 8:

                            Campo = "Nombre";

                            break;

                        case 9:



                            Campo = "SDI";

                            break;

                        case 10:



                            Campo = "TipoTrabajador";

                            break;

                        case 11:



                            Campo = "TipoJornada";

                            break;

                        case 12:



                            Campo = "DiasMes";

                            break;

                        case 13:



                            Campo = "DiasIncapacidad";

                            break;

                        case 14:



                            Campo = "Ausentismos";

                            break;

                        case 15:



                            Campo = "CuotaFija";

                            break;

                        case 16:



                            Campo = "Excedente";

                            break;

                        case 17:



                            Campo = "PrestacionesenDinero";

                            break;

                        case 18:



                            Campo = "GastosMédicosPensionados";

                            break;

                        case 19:



                            Campo = "RiesgoTrabajo";

                            break;

                        case 20:



                            Campo = "InvalidezyVida";

                            break;

                        case 21:



                            Campo = "Guarderias";

                            break;

                        case 22:



                            Campo = "ActualizacionyRecargos";

                            break;

                        case 23:



                            Campo = "DiasBimestre";

                            break;

                        case 24:



                            Campo = "IncapacidadesBimestre";

                            break;

                        case 25:



                            Campo = "AusentismoBimestre";

                            break;

                        case 26:



                            Campo = "RetiroPatronal";

                            break;

                        case 27:



                            Campo = "ActualizacionRecargosBimestral";

                            break;

                        case 28:



                            Campo = "CesantiayVejezPatronal";

                            break;

                        case 29:



                            Campo = "CesantiayVejezTrabajador";

                            break;

                        case 30:



                            Campo = "ActualizacionyRecargosBimestral";

                            break;

                        case 31:



                            Campo = "AportaciónVoluntaria";

                            break;

                        case 32:



                            Campo = "Aportación";

                            break;

                        case 33:



                            Campo = "Amortización";

                            break;

                    }

                    break;

                case "04":

                    Tabla = "Movimiento";

                    switch (pos)

                    {

                        case 1:

                            Campo = "NSS";

                            break;

                        case 2:



                            Campo = "TipoMovimiento";

                            break;

                        case 3:

                            Campo = "FechaMovimiento";

                            break;

                        case 4:

                            Campo = "FolioIncapacidad";

                            break;

                        case 5:

                            Campo = "ValorDescuento";

                            break;

                        case 6:

                            Campo = "Dias";

                            break;

                        case 7:

                            Campo = "SDI";

                            break;

                    }

                    break;

                case "05":

                    Tabla = "Subtotal";

                    switch (pos)

                    {

                        case 1:

                            Campo = "RegistroPatronal";

                            break;

                        case 2:



                            Campo = "RFC";

                            break;

                        case 3:



                            Campo = "FolioSUA";

                            break;

                        case 4:

                            Campo = "FactorActualizacion";

                            break;

                        case 5:



                            Campo = "FactorRecargos";

                            break;

                        case 6:



                            Campo = "CuotaFija";

                            break;

                        case 7:



                            Campo = "Excedente";

                            break;

                        case 8:



                            Campo = "PrestacionesenDinero";

                            break;

                        case 9:



                            Campo = "GastosMedicosPensionados";

                            break;

                        case 10:



                            Campo = "RiesgodeTrabajo";

                            break;

                        case 11:



                            Campo = "InvalidezyVida";

                            break;

                        case 12:



                            Campo = "Guarderias";

                            break;

                        case 13:



                            Campo = "SubTotalIMSS";

                            break;

                        case 14:



                            Campo = "ActualizacionIMSS";

                            break;

                        case 15:



                            Campo = "RecargosIMSS";

                            break;

                        case 16:



                            Campo = "Retiro";

                            break;

                        case 17:



                            Campo = "CesantiayVejez";

                            break;

                        case 18:



                            Campo = "SubtotalRCV";

                            break;

                        case 19:



                            Campo = "ActualizacionRCV";

                            break;

                        case 20:



                            Campo = "RecargosRCV";

                            break;

                        case 21:



                            Campo = "AportacionVoluntaria";

                            break;

                        case 22:



                            Campo = "AportacionsinCredito";

                            break;

                        case 23:



                            Campo = "AportacionconCredito";

                            break;

                        case 24:



                            Campo = "Amortizacion";

                            break;

                        case 25:



                            Campo = "ActInfonavit";

                            break;

                        case 26:



                            Campo = "RecargosInfonavit";

                            break;

                        case 27:



                            Campo = "Multas";

                            break;

                    }

                    break;

                case "06":

                    Tabla = "Total";

                    switch (pos)

                    {

                        case 1:

                            Campo = "RegistroPatronal";

                            break;

                        case 2:

                            Campo = "RFC";

                            break;

                        case 3:

                            Campo = "FolioSUA";

                            break;

                        case 4:

                            Campo = "FechaMovimiento";

                            break;

                        case 5:

                            Campo = "NumeroDisco";

                            break;

                        case 6:

                            Campo = "SubTotalIMSS";

                            break;

                        case 7:

                            Campo = "SubtotalRCV";

                            break;

                        case 8:

                            Campo = "AportacionsinCredito";

                            break;

                        case 9:

                            Campo = "AportacionconCreditoyAmortizacion";

                            break;

                    }

                    break;

            }

            Mensaje = ex.Message;

            Valor = v;

        }



        public FileInfo Archivo { get; set; }

        public string Tabla { get; set; }

        public string Campo { get; set; }

        public string Mensaje { get; set; }

        public string Valor { get; set; }

        public int Fila { get; set; }

    }
}
