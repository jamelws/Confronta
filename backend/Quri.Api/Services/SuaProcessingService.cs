using Quri.Api.Extensions;
using Quri.Api.Models;
using SUAEmisiones.Logica;

namespace Quri.Api.Services;

public class SuaProcessingService
{
    public async Task<SuaResponse> ProcessFileAsync(IFormFile file, CancellationToken cancellationToken)
    {
        string? tempFile = null;

        try
        {
            tempFile = await TempFileService.SaveAsync(file, ".SUA", cancellationToken);
            var funciones = new Funciones();
            var sua = await Task.Run(() => funciones.ProcesarArchivoSUA(tempFile), cancellationToken);

            return new SuaResponse
            {
                Summary = new SuaSummaryDto
                {
                    Patronales = sua.Patronales.Count,
                    Asegurados = sua.Asegurados.Count,
                    Movimientos = sua.Movimientos.Count,
                    Subtotales = sua.Subtotales.Count,
                    Totales = sua.Totales.Count
                },
                Patronales = sua.Patronales.ToDictionaryList(),
                Asegurados = sua.Asegurados.ToDictionaryList(),
                Movimientos = sua.Movimientos.ToDictionaryList(),
                Subtotales = sua.Subtotales.ToDictionaryList(),
                Totales = sua.Totales.ToDictionaryList()
            };
        }
        finally
        {
            TempFileService.Cleanup(tempFile);
        }
    }
}
