using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Emisiones
{
    public class Emision
    {
        public Emision()
        {
            Caratulas = new List<Caratula>();
            Mensuales = new List<Mensual>();
            Bimestrales = new List<Bimestral>();
            // Inicializaciones añadidas para evitar CS8618
            RegistroPatronal = string.Empty;
            Errores = new List<Error>();
        }

        public string RegistroPatronal { get; set; }
       
        public List<Mensual> Mensuales { get; set; }
        public List<Bimestral> Bimestrales { get; set; }
        public List<Error> Errores { get; set; }
        public List<Caratula> Caratulas { get; set; }

    }

    
    
}
