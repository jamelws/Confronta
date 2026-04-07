using Microsoft.AspNetCore.Mvc;
using Quri.Api.Models;
using Quri.Api.Services;

namespace Quri.Api.Controllers;

[ApiController]
[Route("api/comparativo")]
public class ComparativoController : ControllerBase
{
    [HttpPost]
    public IActionResult Compare([FromBody] ComparativoRequest request, [FromServices] ComparativoProcessingService service)
    {
        var result = service.Process(request);
        return Ok(result);
    }
}
