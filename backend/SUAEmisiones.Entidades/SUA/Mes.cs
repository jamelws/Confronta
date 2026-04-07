using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.SUA
{
    public class Mes

    {

        public Mes(int mes)

        {

            Numero = mes;

            Thread.CurrentThread.CurrentCulture = new CultureInfo("es-MX");

            Thread.CurrentThread.CurrentUICulture = new CultureInfo("es-MX");

            string smes = new DateTime(2010, mes, 1).ToString("MMMM", Thread.CurrentThread.CurrentCulture);

            Descripcion = smes.Substring(0, 1).ToUpper() + smes.Substring(1, smes.Length - 1).ToLower();

        }



        public int Numero { get; set; }

        public string Descripcion { get; set; }

    }
}
