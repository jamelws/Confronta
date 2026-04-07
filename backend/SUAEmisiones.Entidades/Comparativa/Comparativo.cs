using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Comparativa
{
    public class Comparativo
    {
        public Comparativo() { 
            Generales = new List<General>();
            Trabajadores = new List<Trabajador>();
            Movimientos = new List<Movimiento>();
        }
        public List<General> Generales { get; set; }
        public List<Trabajador> Trabajadores { get; set; }
        public List<Movimiento> Movimientos { get; set; }
    }
}
