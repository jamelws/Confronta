using System;
using System.Collections.Generic;
using System.Text;

namespace SUAEmisiones.Entidades.Emisiones
{
    public class Caratula
    {
        public string Nombre { get; set; }
        public int Ejercicio { get; set; }
        public Mes Periodo { get; set; }
        public string RegistroPatronal { get; set; }
        public string NumeroPropuestaIMSS { get; set; }
        public int Dias { get; set; }
        public int TotalCotizantesIMSS { get; set; }
        public decimal PrimaRiesgosTrabajo { get; set; }
        public int TipoDocumento { get; set; }
        public double CuotaFija { get; set; }
        public double ExcedentePatronal { get; set; }
        public double ExcedenteObrero { get; set; }
        public double PrestacionesDineroPatronal { get; set; }
        public double PrestacionesDineroObrero { get; set; }
        public double GastosMédicosPensionadosPatronal { get; set; }
        public double GastosMédicosPensionadosObrero { get; set; }
        public double RiesgosTrabajo { get; set; }
        public double InvalidezVidaPatronal { get; set; }
        public double InvalidezVidaObrero { get; set; }
        public double GuarderíasPrestacionesSociales { get; set; }

        public double Total { get; set; }

        public string? NumeroPropuestaRCV { get; set; }
        public int? TotalCotizantesRCV { get; set; }
        public int? TipoDocumentoRCV { get; set; }
        public double? NumeroAcreditados { get; set; }
        public double? TotalAportacionPatInfonavit { get; set; }
        public double? AportacionPatSCInfonavit { get; set; }
        public double? AportacionPatCCInfonavit { get; set; }
        public double? Amortizacion { get; set; }
        public double? AportPatCCDetInfonavitAmort { get; set; }
        public double? SumaInfonavit { get; set; }
        public double? RetiroRCV { get; set; }
        public double? CesantiaVejezPatronal { get; set; }
        public double? CesantiaVejezObrero { get; set; }
        public double? SumaRCV { get; set; }
        public double? TotalRCV { get; set; }
    }
}
