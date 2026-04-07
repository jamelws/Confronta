using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades.Emisiones
{
    public class Error
    {
        public Error(string archivo, string tabla, int fila, int pos, string valor, Exception ex)
        {
            Archivo = new FileInfo(archivo);
            Fila = fila;
            switch (tabla)
            {
                case "Mensual":
                    Tabla = tabla;
                    switch (pos)
                    {
                        case 1:
                            Campo = "NSS";
                            break;
                        case 2:
                            Campo = "Nombre";
                            break;
                        case 3:
                            Campo = "Origen del Movimiento";
                            break;
                        case 4:
                            Campo = "Tipo del Movimiento";
                            break;
                        case 5:
                            Campo = "Fecha del Movimiento";
                            break;
                        case 6:
                            Campo = "Días";
                            break;
                        case 7:
                            Campo = "Salario Diario";
                            break;
                        case 8:
                            Campo = "Cuota Fija";
                            break;
                        case 9:
                            Campo = "Excedente Patronal";
                            break;
                        case 10:
                            Campo = "Excedente Obrero";
                            break;
                        case 11:
                            Campo = "Prestaciones en Dinero Patronal";
                            break;
                        case 12:
                            Campo = "Prestaciones en Dinero Obrero";
                            break;
                        case 13:
                            Campo = "Gastos Médicos y Pensionados Patronal";
                            break;
                        case 14:
                            Campo = "Gastos Médicos y Pensionados Obrero";
                            break;
                        case 15:
                            Campo = "Riesgos de Trabajo";
                            break;
                        case 16:
                            Campo = "Invalidez y Vida Patronal";
                            break;
                        case 17:
                            Campo = "Invalidez y Vida Obrero";
                            break;
                        case 18:
                            Campo = "Guarderías y Prestaciones Sociales";
                            break;
                        case 19:
                            Campo = "Total";
                            break;
                    }
                    break;
                case "Bimestral":
                    Tabla = tabla;
                    switch (pos)
                    {
                        case 1:
                            Campo = "NSS";
                            break;
                        case 2:
                            Campo = "Nombre";
                            break;
                        case 3:
                            Campo = "Origen del Movimiento";
                            break;
                        case 4:
                            Campo = "Tipo del Movimiento";
                            break;
                        case 5:
                            Campo = "Fecha del Movimiento";
                            break;
                        case 6:
                            Campo = "Días";
                            break;
                        case 7:
                            Campo = "Salario Diario";
                            break;
                        case 8:
                            Campo = "Retiro";
                            break;
                        case 9:
                            Campo = "Cesantía en Edad Avanzada y Vejez Patronal";
                            break;
                        case 10:
                            Campo = "Cesantía en Edad Avanzada y Vejez Obrero";
                            break;
                        case 11:
                            Campo = "Subtotal RCV";
                            break;
                        case 12:
                            Campo = "Aportación Patronal";
                            break;
                        case 13:
                            Campo = "Tipo de Descuento";
                            break;
                        case 14:
                            Campo = "Valor de Descuento";
                            break;
                        case 15:
                            Campo = "Número de Crédito";
                            break;
                        case 16:
                            Campo = "Amortización";
                            break;
                        case 17:
                            Campo = "Subtotal Infonavit";
                            break;
                        case 18:
                            Campo = "Total";
                            break;

                    }
                    break;
                default:
                    // Si 'tabla' no coincide con casos esperados, guardar el valor recibido para traza
                    Tabla = tabla;
                    break;
            }
            Mensaje = ex.Message;
            Valor = valor;
        }

        public FileInfo Archivo { get; set; }
        public string Tabla { get; set; } = string.Empty;
        public string Campo { get; set; } = string.Empty;
        public string Mensaje { get; set; }
        public string Valor { get; set; }
        public int Fila { get; set; }
    }

}
