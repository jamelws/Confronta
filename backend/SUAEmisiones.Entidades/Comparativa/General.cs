using DocumentFormat.OpenXml.EMMA;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Comparativa
{
    public class General
    {
        public int Mes { get; set; }
        public int Ejercicio { get; set; }

        public string RPSUA { get; set; }
        public string RPEMA { get; set; }
        public Estado ResultadoRP { get; set; }
        public long DiasCotSUA { get; set; }
        public int DiasCotEMA { get; set; }
        public Estado ResultadoDias { get; set; }
        public long NoTrabSUA { get; set; }
        public double? NoTrabEMA { get; set; }
        public Estado ResultadoNoTrab { get; set; }
        public decimal PRTSUA { get; set; }
        public decimal PRTEMA { get; set; }
        public double PRTDIF { get; set; }
        public Estado ResultadoPRT { get; set; }

    }
}
