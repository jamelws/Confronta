using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.SUA
{
    public class Subtotal

    {



        public int Ejercicio { get; set; }

        /// <summary>

        /// Registro Patronal

        /// </summary>

        public string RegistroPatronal { get; set; }



        /// <summary>

        /// RFC

        /// </summary>

        public string RFC { get; set; }

        public string Mes { get; set; }




        /// <summary>
        /// FolioSUA
        /// </summary>

        public string FolioSUA { get; set; }

        public decimal CuotaFija { get; set; }
        public decimal Excedente { get; set; }
        

        /// <summary>
        /// Fecha de pago
        /// </summary>
        public string FechaPago { get; set; }


        /// <summary>
        /// Número de disco
        /// </summary>
        public string NoDisco { get; set; }




        /// <summary>

        /// SubTotal IMSS

        /// </summary>

        public decimal SubTotalIMSS { get; set; }





        
        public decimal PrestacionesenDinero { get; set; }
        public decimal GastosMedicosPensionados { get; set; }
        public decimal RiesgodeTrabajo { get; set; }
        public decimal InvalidezyVida { get; set; }
        public decimal Guarderias { get; set; }
        public decimal ActualizacionIMSS { get; set; }
        public decimal RecargosIMSS { get; set; }
        public decimal Retiro { get; set; }
        public decimal CesantiayVejez { get; set; }

        /// <summary>
        /// Subtotal RCV
        /// </summary>
        public decimal SubtotalRCV { get; set; }
        public decimal ActualizacionRCV { get; set; }
        public decimal RecargosRCV { get; set; }
        public decimal AportacionVoluntaria { get; set; }

        /// <summary>
        /// Aportación sin Credito
        /// </summary>
        public decimal AportacionsinCredito { get; set; }



        /// <summary>
        /// Aportación con Credito y7 amortizacion
        /// </summary>
        public decimal AportacionconCredito { get; set; }
        public decimal Amortizacion { get; set; }
        public decimal ActInfonavit { get; set; }
        public decimal RecargosInfonavit { get; set; }
        public decimal Multas { get; set; }
    }
}
