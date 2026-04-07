using DocumentFormat.OpenXml.EMMA;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Comparativa
{
    public class Movimiento
    {
        public Movimiento(SUAEmisiones.Entidades.SUA.Asegurado a, SUAEmisiones.Entidades.SUA.Movimiento mov, SUAEmisiones.Entidades.Emisiones.Mensual mens, int mes, int ejercicio)
        {

            Ejercicio = ejercicio;
            Mes = mes;

            RegistroPatronal = mov != null ? mov.RegistroPatronal : null;

            NSS = mov?.NSS;

            // FIX: el nombre viene del asegurado SUA (si existe)
            Nombre = a?.Nombre;

            TipoMovimientoSUA = mov?.TipoMovimiento;
            FechaSUA = mov?.FechaMovimiento;
            FechaEMA = mens?.FechadelMovimiento;
            FechaNomina = null;
            TipoMovimientoEMA = mens?.TipodelMovimiento;
            SBCSUA = mov?.SDI;
            SBCEMA = mens?.SalarioDiario;           

        }
        public int Mes { get; set; }
        public int Ejercicio { get; set; }
        public string RegistroPatronal { get; set; }
        public string NSS { get; set; }
        public string Nombre { get; set; }
        public string TipoMovimientoSUA { get; set; }
        public string TipoMovimientoEMA { get; set; }
        public DateTime? FechaSUA { get; set; }
        public DateTime? FechaEMA { get; set; }
        public DateTime? FechaNomina { get; set; }
        public decimal? SBCSUA { get; set; }
        public double? SBCEMA { get; set; }
        public double? Diferencia { get; set; }
        public Estado ResultadoSBC { get; set; }

    }
}
