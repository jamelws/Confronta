using DocumentFormat.OpenXml.EMMA;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Comparativa
{
    public class Trabajador
    {
        public Trabajador() { 
        
        }
        public int Mes { get; set; }
        public string RegistroPatronal { get; set; }
        public string NSS_SUA { get; set; }
        public string NSS_EMA { get; set; }
        public Estado ResultadoNSS { get; set; }
        public string Nombre_SUA { get; set; }
        public string Nonmbre_EMA { get; set; }
        public Estado ResultadoNombre { get; set; }

    }
}
