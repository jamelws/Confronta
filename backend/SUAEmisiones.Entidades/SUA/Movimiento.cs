using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.ComponentModel.DataAnnotations;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.SUA
{
    public class Movimiento
    {
        public int Ejercicio { get; set; }
        public string Mes { get; set; }

        /// <summary>
        /// Registro Patronal
        /// </summary>

        public string RegistroPatronal { get; set; }



        /// <summary>
        /// Numero de Seguro social
        /// </summary>
        public string NSS { get; set; }



        /// <summary>
        /// Tipo de Movimiento
        /// </summary>
        public string TipoMovimiento { get; set; }



        /// <summary>
        /// Fecha del Movimiento
        /// </summary>
        public DateTime? FechaMovimiento { get; set; }



        /// <summary>
        /// Folio de la incapacidad
        /// </summary>
        public string FolioIncapacidad { get; set; }



        /// <summary>
        /// Valor del descuento
        /// </summary>
        public decimal? ValorDescuento { get; set; }

        [Browsable(false)]
        [Display(AutoGenerateField = false)]
        public string sValorDescuento { get; set; }



        /// <summary>
        /// Dias solo en los tipos de movimiento 12
        /// </summary>
        public decimal? Dias { get; set; }

        /// <summary>
        /// Tipo de descuento solo en los tipos de movimiento 15,16,17,18,19
        /// </summary>
        public string TipoDescuento { get; set; }



        /// <summary>
        /// Salario Diario Integrado
        /// </summary>
        public decimal? SDI { get; set; }

    }
}
