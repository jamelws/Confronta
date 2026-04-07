export interface TableDataset {
  title: string;
  rows: Record<string, unknown>[];
}

export interface SuaResponse {
  summary: {
    patronales: number;
    asegurados: number;
    movimientos: number;
    subtotales: number;
    totales: number;
  };
  patronales: Record<string, unknown>[];
  asegurados: Record<string, unknown>[];
  movimientos: Record<string, unknown>[];
  subtotales: Record<string, unknown>[];
  totales: Record<string, unknown>[];
}

export interface EmisionResponse {
  summary: {
    caratulas: number;
    mensuales: number;
    bimestrales: number;
  };
  caratulas: Record<string, unknown>[];
  mensuales: Record<string, unknown>[];
  bimestrales: Record<string, unknown>[];
}

export interface ComparativoResponse {
  summary: {
    generales: number;
    trabajadores: number;
    movimientos: number;
  };
  generales: Record<string, unknown>[];
  trabajadores: Record<string, unknown>[];
  movimientos: Record<string, unknown>[];
}
