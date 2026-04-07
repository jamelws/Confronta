using Microsoft.AspNetCore.Mvc;
using Quri.Api.Services;

namespace Quri.Api.Controllers;

[ApiController]
[Route("api/emisiones")]
public class EmisionesController : ControllerBase
{
    [HttpPost("parse")]
    [RequestSizeLimit(250_000_000)]
    public async Task<IActionResult> Parse([FromForm] IFormFile file, [FromServices] EmisionProcessingService service, CancellationToken cancellationToken)
    {
        if (file is null || file.Length == 0) return BadRequest("A valid .xls file is required.");
        var extension = Path.GetExtension(file.FileName);
        if (!string.Equals(extension, ".xls", StringComparison.OrdinalIgnoreCase))
            return BadRequest("Only legacy .xls emission files are supported.");

        var result = await service.ProcessFileAsync(file, cancellationToken);
        return Ok(result);
    }
}
