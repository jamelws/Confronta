using Quri.Api.Extensions;
using Quri.Api.Models;
using SUAEmisiones.Logica;

namespace Quri.Api.Services;

public class EmisionProcessingService
{
    public async Task<EmisionResponse> ProcessFileAsync(IFormFile file, CancellationToken cancellationToken)
    {
        string? tempFile = null;

        try
        {
            tempFile = await TempFileService.SaveAsync(file, ".xls", cancellationToken);
            var funciones = new FuncionesEmision();
            var emision = await Task.Run(() => funciones.ProcesarArchivoEmision(tempFile), cancellationToken);

            return new EmisionResponse
            {
                Summary = new EmisionSummaryDto
                {
                    Caratulas = emision.Caratulas.Count,
                    Mensuales = emision.Mensuales.Count,
                    Bimestrales = emision.Bimestrales.Count
                },
                Caratulas = emision.Caratulas.ToDictionaryList(),
                Mensuales = emision.Mensuales.ToDictionaryList(),
                Bimestrales = emision.Bimestrales.ToDictionaryList()
            };
        }
        finally
        {
            TempFileService.Cleanup(tempFile);
        }
    }
}
