using System;

namespace SUAEmisiones.Entidades.SUA
{
    public class Asegurado
    {

        public int Ejercicio { get; set; }
        /// <summary>
        /// Mes y año
        /// </summary>
        public string Mes { get; set; }

        /// <summary>
        /// Registro Patronal
        /// </summary>
        public string RegistroPatronal { get; set; }

        /// <summary>
        /// RFC del Patron
        /// </summary>
        public string RFCPatrón { get; set; }

        /// <summary>
        /// Fecha
        /// </summary>
        public string Fecha { get; set; }


        /// <summary>
        /// NSS
        /// </summary>
        public string NumeroSeguridadSocial { get; set; }

        /// <summary>
        /// RFC Asegurado
        /// </summary>
        public string RFCAsegurado { get; set; }

        /// <summary>
        /// CURP
        /// </summary>
        public string CURP { get; set; }

        /// <summary>
        /// CreditoInfonavit
        /// </summary>
        public string CreditoInfonavit { get; set; }

        /// <summary>
        /// FechaInicio dl Credito
        /// </summary>
        public DateTime? FechaInicioCredito { get; set; }

        /// <summary>
        /// Movimiento
        /// </summary>
        public string Movimiento { get; set; }


        /// <summary>
        /// Nombre
        /// </summary>
        public string Nombre { get; set; }

        /// <summary>
        /// SDI
        /// </summary>
        public decimal? SDI { get; set; }



        /// <summary>
        /// Tipo de Trabajador
        /// </summary>
        public string TipoTrabajador { get; set; }



        /// <summary>
        /// Tipo de Jornada
        /// </summary>
        public string TipoJornada { get; set; }



        /// <summary>
        /// Dias del Mes
        /// </summary>
        public int? DiasMes { get; set; }



        /// <summary>
        /// Dias de Incapacidad
        /// </summary>
        public int? DiasIncapacidad { get; set; }



        /// <summary>
        /// Ausentismos
        /// </summary>
        public string Ausentismos { get; set; }



        /// <summary>
        /// Cuota Fija
        /// </summary>
        public decimal? CuotaFija { get; set; }



        /// <summary>
        /// Excedente
        /// </summary>
        public decimal? Excedente { get; set; }



        /// <summary>
        /// Prestacioness en Dinero
        /// </summary>
        public decimal? PrestacionesenDinero { get; set; }



        /// <summary>
        /// Gastos Médicos de Pensionados
        /// </summary>
        public decimal? GastosMédicosPensionados { get; set; }



        /// <summary>
        /// Riesgo de Trabajo
        /// </summary>
        public decimal? RiesgoTrabajo { get; set; }



        /// <summary>
        /// Invalidez y Vida
        /// </summary>
        public decimal? InvalidezyVida { get; set; }



        /// <summary>
        /// Guarderias
        /// </summary>
        public decimal? Guarderias { get; set; }



        /// <summary>
        /// Antualizacion y Recargos
        /// </summary>
        public decimal? ActualizacionyRecargos { get; set; }



        /// <summary>
        /// Dias del Bimestre
        /// </summary>
        public int? DiasBimestre { get; set; }



        /// <summary>
        /// Incapacidades Bimestre
        /// </summary>
        public decimal? IncapacidadesBimestre { get; set; }



        /// <summary>
        /// Ausentismos Bimestre
        /// </summary>
        public decimal? AusentismoBimestre { get; set; }



        /// <summary>
        /// Retiro patronal
        /// </summary>
        public decimal? RetiroPatronal { get; set; }



        /// <summary>
        /// Actualizacion y Recargos Bimestral
        /// </summary>
        public decimal? ActualizacionRecargosBimestral { get; set; }



        /// <summary>
        /// Cesantia y Vejez Patron
        /// </summary>
        public decimal? CesantiayVejezPatronal { get; set; }



        /// <summary>
        /// Cesantia y Vejez Trabajador
        /// </summary>
        public decimal? CesantiayVejezTrabajador { get; set; }



        /// <summary>
        /// Actualizacion y Recargos Bimestral
        /// </summary>
        public decimal? ActualizacionyRecargosBimestral { get; set; }



        /// <summary>
        /// Aportación voluntaria
        /// </summary>
        public decimal? AportaciónVoluntaria { get; set; }



        /// <summary>
        /// Aportacion
        /// </summary>
        public decimal? Aportación { get; set; }



        /// <summary>
        /// Amortización
        /// </summary>
        public decimal? Amortización { get; set; }
    }
}
