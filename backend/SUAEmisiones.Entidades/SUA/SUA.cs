using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.SUA
{
    public class SUA
    {
        public SUA() { }
        public SUA(string ruta)
        {
            if (ruta != "")
            {
                this.Archivo = new FileInfo(ruta);
            }
            Patronales = new List<Patronal>();

            Asegurados = new List<Asegurado>();

            Movimientos = new List<Movimiento>();

            Subtotales = new List<Subtotal>();

            Totales = new List<Total>();

        }

        [Description("Archivo procesado")]

        public FileInfo Archivo { get; set; }

        [Description("Ejercicio")]

        public int Ejercicio { get; set; }



        public Mes Mes { get; set; }

        public List<Patronal> Patronales { get; set; }

        public List<Asegurado> Asegurados { get; set; }

        public List<Movimiento> Movimientos { get; set; }

        public List<Subtotal> Subtotales { get; set; }

        public List<Total> Totales { get; set; }

        public List<Error> Errores = new List<Error>();

    }
}
