using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.SUA
{
    public class Total
    {

        public int Ejercicio { get; set; }
        public string RegistroPatronal { get; set; }
        public string RFC { get; set; }
        public string Mes { get; set; }
        public string FolioSUA { get; set; }
        public string FechaPago { get; set; }
        public string NoDisco { get; set; }
        public decimal SubTotalIMSS { get; set; }
        public decimal SubTotalRCV { get; set; }
        public decimal Aportacionsincredito { get; set; }
        public decimal AportacionconcreditoyAmort { get; set; }


    }
}
