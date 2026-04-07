namespace Quri.Api.Models;

public class SuaResponse
{
    public required SuaSummaryDto Summary { get; set; }
    public required List<Dictionary<string, object?>> Patronales { get; set; }
    public required List<Dictionary<string, object?>> Asegurados { get; set; }
    public required List<Dictionary<string, object?>> Movimientos { get; set; }
    public required List<Dictionary<string, object?>> Subtotales { get; set; }
    public required List<Dictionary<string, object?>> Totales { get; set; }
}

public class SuaSummaryDto
{
    public int Patronales { get; set; }
    public int Asegurados { get; set; }
    public int Movimientos { get; set; }
    public int Subtotales { get; set; }
    public int Totales { get; set; }
}

public class EmisionResponse
{
    public required EmisionSummaryDto Summary { get; set; }
    public required List<Dictionary<string, object?>> Caratulas { get; set; }
    public required List<Dictionary<string, object?>> Mensuales { get; set; }
    public required List<Dictionary<string, object?>> Bimestrales { get; set; }
}

public class EmisionSummaryDto
{
    public int Caratulas { get; set; }
    public int Mensuales { get; set; }
    public int Bimestrales { get; set; }
}

public class ComparativoRequest
{
    public required SuaComparisonPayload Sua { get; set; }
    public required EmisionComparisonPayload Emisiones { get; set; }
}

public class SuaComparisonPayload
{
    public required List<SUAEmisiones.Entidades.SUA.Patronal> Patronales { get; set; }
    public required List<SUAEmisiones.Entidades.SUA.Asegurado> Asegurados { get; set; }
    public required List<SUAEmisiones.Entidades.SUA.Movimiento> Movimientos { get; set; }
    public required List<SUAEmisiones.Entidades.SUA.Subtotal> Subtotales { get; set; }
    public required List<SUAEmisiones.Entidades.SUA.Total> Totales { get; set; }
}

public class EmisionComparisonPayload
{
    public required List<SUAEmisiones.Entidades.Emisiones.Caratula> Caratulas { get; set; }
    public required List<SUAEmisiones.Entidades.Emisiones.Mensual> Mensuales { get; set; }
    public required List<SUAEmisiones.Entidades.Emisiones.Bimestral> Bimestrales { get; set; }
}

public class ComparativoResponse
{
    public required ComparativoSummaryDto Summary { get; set; }
    public required List<Dictionary<string, object?>> Generales { get; set; }
    public required List<Dictionary<string, object?>> Trabajadores { get; set; }
    public required List<Dictionary<string, object?>> Movimientos { get; set; }
}

public class ComparativoSummaryDto
{
    public int Generales { get; set; }
    public int Trabajadores { get; set; }
    public int Movimientos { get; set; }
}
