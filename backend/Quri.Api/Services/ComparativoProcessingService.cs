using Quri.Api.Extensions;
using Quri.Api.Models;
using SUAEmisiones.Logica;
using SUAEmisiones.Entidades.Comparativa;
using SUAEmisiones.Entidades.Emisiones;
using SUAEmisiones.Entidades.SUA;

namespace Quri.Api.Services;

public class ComparativoProcessingService
{
    public ComparativoResponse Process(ComparativoRequest request)
    {
        var meses = request.Sua.Patronales
            .Select(p => new { p.Ejercicio, MesTexto = p.Mes })
            .Where(x => !string.IsNullOrWhiteSpace(x.MesTexto) && x.MesTexto.Length >= 2)
            .Select(x => new MesAno(int.Parse(x.MesTexto[..2]), x.Ejercicio))
            .GroupBy(x => new { x.Ejercicio, x.Mes })
            .Select(x => x.First())
            .OrderBy(x => x.Ejercicio)
            .ThenBy(x => x.Mes)
            .ToList();

        var acumulado = new List<Comparativo>();

        foreach (var ma in meses)
        {
            var sua = new SUA
            {
                Patronales = request.Sua.Patronales.Where(x => x.Ejercicio == ma.Ejercicio && x.Mes == $"{ma.Mes:00}{ma.Ejercicio}").ToList(),
                Asegurados = request.Sua.Asegurados.ToList(),
                Movimientos = request.Sua.Movimientos.Where(x => x.Ejercicio == ma.Ejercicio && x.Mes == $"{ma.Mes:00}{ma.Ejercicio}").ToList(),
                Subtotales = request.Sua.Subtotales.ToList(),
                Totales = request.Sua.Totales.ToList()
            };

            var emision = new Emision
            {
                Caratulas = request.Emisiones.Caratulas.ToList(),
                Mensuales = request.Emisiones.Mensuales.Where(x => x.Ejercicio == ma.Ejercicio && x.Mes.Numero == ma.Mes).ToList(),
                Bimestrales = request.Emisiones.Bimestrales.Where(x => x.Ejercicio == ma.Ejercicio && x.Bimestre == ma.Bimestre).ToList()
            };

            var resultado = FuncionesComparativa.ObtenerComparativo(ma.Ejercicio, ma.Mes, sua, emision, acumulado);
            acumulado.Add(resultado);
        }

        var combinado = new Comparativo();
        foreach (var item in acumulado)
        {
            combinado.Generales.AddRange(item.Generales);
            combinado.Trabajadores.AddRange(item.Trabajadores);
            combinado.Movimientos.AddRange(item.Movimientos);
        }

        return new ComparativoResponse
        {
            Summary = new ComparativoSummaryDto
            {
                Generales = combinado.Generales.Count,
                Trabajadores = combinado.Trabajadores.Count,
                Movimientos = combinado.Movimientos.Count
            },
            Generales = combinado.Generales.ToDictionaryList(),
            Trabajadores = combinado.Trabajadores.ToDictionaryList(),
            Movimientos = combinado.Movimientos.ToDictionaryList()
        };
    }

    private record MesAno(int Mes, int Ejercicio)
    {
        public int Bimestre => Mes % 2 == 0 ? Mes / 2 : (Mes + 1) / 2;
    }
}
