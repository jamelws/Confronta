using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Emisiones
{
    public class Bimestral
    {
        public int Ejercicio { get; set; }
        public int Bimestre { get; set; }
        public string Archivo { get; set; }
        public string NSS { get; set; }
        public string Nombre { get; set; }
        public string OrigendelMovimiento { get; set; }
        public string TipodelMovimiento { get; set; }
        public DateTime? FechadelMovimiento { get; set; }
        public int Días { get; set; }
        public double SalarioDiario { get; set; }
        public double Retiro { get; set; }
        public double CesantíaenEdadAvanzadayVejezPatronal { get; set; }
        public double CesantíaenEdadAvanzadayVejezObrero { get; set; }
        public double SubtotalRCV { get; set; }
        public double AportaciónPatronal { get; set; }
        public string TipodeDescuento { get; set; }
        public double ValordeDescuento { get; set; }
        public string NúmerodeCrédito { get; set; }
        public double Amortización { get; set; }
        public double SubtotalInfonavit { get; set; }
        public double Total { get; set; }
    }
}
