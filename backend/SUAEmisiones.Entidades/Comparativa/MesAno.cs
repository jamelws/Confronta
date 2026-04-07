using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Comparativa
{
    public class MesAno
    {
        public MesAno(int mes, int anio)
        {
            this.Mes = mes;
            switch (mes)
            {
                case 1:
                case 2:
                    this.Bimestre = 1;
                    break;
                case 3:
                case 4:
                    this.Bimestre = 2;
                    break;
                case 5:
                case 6:
                    this.Bimestre = 3;
                    break;
                case 7:
                case 8:
                    this.Bimestre = 4;
                    break;
                case 9:
                case 10:
                    this.Bimestre = 5;
                    break;
                case 11:
                case 12:
                    this.Bimestre = 6;
                    break;
            }
            this.Ejercicio = anio;
        }

        public int Mes { get; set; }
        public int Bimestre { get; set; }
        public int Ejercicio { get; set; }
    }
}
