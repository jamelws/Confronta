using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Emisiones
{
    public class Mensual
    {
        public int Ejercicio { get; set; }
        public Mes Mes { get; set; }
        public string Archivo { get; set; }
        public string NSS { get; set; }
        public string Nombre { get; set; }
        public string OrigendelMovimiento { get; set; }
        public string TipodelMovimiento { get; set; }
        public DateTime? FechadelMovimiento { get; set; }
        public int Días { get; set; }
        public double SalarioDiario { get; set; }
        public double CuotaFija { get; set; }
        public double ExcedentePatronal { get; set; }
        public double ExcedenteObrero { get; set; }
        public double PrestacionesenDineroPatronal { get; set; }
        public double PrestacionesenDineroObrero { get; set; }
        public double GastosMédicosyPensionadosPatronal { get; set; }
        public double GastosMédicosyPensionadosObrero { get; set; }
        public double RiesgosdeTrabajo { get; set; }
        public double InvalidezyVidaPatronal { get; set; }
        public double InvalidezyVidaObrero { get; set; }
        public double GuarderíasyPrestacionesSociales { get; set; }
        public double Total { get; set; }
    }

}
