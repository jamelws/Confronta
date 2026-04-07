using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.SUA
{
    public class Patronal
    {
        public int Ejercicio { get; set; }
        public string Mes { get; set; }
        /// <summary>
        /// Registro Patronal
        /// </summary>
        public string RegistroPatronal { get; set; }

        /// <summary>
        /// RFC
        /// </summary>
        public string RFC { get; set; }

        /// <summary>
        /// Fólio Disco
        /// </summary>
        public string FolioDisco { get; set; }

        /// <summary>
        /// Nombre
        /// </summary>
        public string Nombre { get; set; }



        /// <summary>
        /// Domicilio
        /// </summary>
        public string Domicilio { get; set; }



        /// <summary>
        /// Entidad Federativa
        /// </summary>
        public string EntidadFederativa { get; set; }



        /// <summary>
        /// Codigo Postal
        /// </summary>
        public string CP { get; set; }

        /// <summary>
        /// Telefono
        /// </summary>
        public string Telefono { get; set; }

        /// <summary>
        /// Prima de Riesgos de Trabajo
        /// </summary>

        public string PrimaRiesgos { get; set; }

        /// <summary>
        /// Inicio de la vigencia de la Prima de Riesgo de trabajo
        /// </summary>

        public DateTime? InicioVigenciaPrimaRiesgos { get; set; }



        /// <summary>
        /// Actividad
        /// </summary>
        public string Actividad { get; set; }



        /// <summary>
        /// Delegacion del IMSS
        /// </summary>
        public string Delegacion { get; set; }



        /// <summary>
        /// Subdelegacion del IMSS
        /// </summary>
        public string SubDelegacion { get; set; }



        /// <summary>
        /// Area Geografica
        /// </summary>
        public string AreaGeografica { get; set; }



        /// <summary>
        /// Dias Cotizados
        /// </summary>
        public Int64? DiasCotizados { get; set; }



        /// <summary>
        /// Numero de Trabajadores
        /// </summary>
        public Int64 NumeroTrabajadores { get; set; }

    }
}
