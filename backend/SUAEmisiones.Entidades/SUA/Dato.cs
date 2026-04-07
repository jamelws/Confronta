using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.SUA
{
    public class Dato

    {

        public Dato(string t, string i)

        {

            Tipo = t;

            Informacion = i;

        }

        public Dato()

        {

            Tipo = string.Empty;

            Informacion = string.Empty;

        }



        public string Tipo { get; set; }

        public string Informacion { get; set; }

    }
}
