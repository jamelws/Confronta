using Microsoft.AspNetCore.Mvc;
using Quri.Api.Services;

namespace Quri.Api.Controllers;

[ApiController]
[Route("api/sua")]
public class SuaController : ControllerBase
{
    [HttpPost("parse")]
    [RequestSizeLimit(250_000_000)]
    public async Task<IActionResult> Parse([FromForm] IFormFile file, [FromServices] SuaProcessingService service, CancellationToken cancellationToken)
    {
        if (file is null || file.Length == 0) return BadRequest("A valid .SUA file is required.");
        var extension = Path.GetExtension(file.FileName);
        if (!string.Equals(extension, ".sua", StringComparison.OrdinalIgnoreCase))
            return BadRequest("Only .SUA files are supported.");

        var result = await service.ProcessFileAsync(file, cancellationToken);
        return Ok(result);
    }
}
