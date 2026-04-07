import { Injectable, signal } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { Observable, tap } from 'rxjs';
import { ComparativoResponse, EmisionResponse, SuaResponse } from '../shared/models/api.models';

@Injectable({ providedIn: 'root' })
export class ApiService {
  private readonly baseUrl = 'https://localhost:7188/api';

  suaData = signal<SuaResponse | null>(null);
  emisionesData = signal<EmisionResponse | null>(null);
  comparativoData = signal<ComparativoResponse | null>(null);

  constructor(private readonly http: HttpClient) {}

  parseSua(file: File): Observable<SuaResponse> {
    const formData = new FormData();
    formData.append('file', file, file.name);

    return this.http.post<SuaResponse>(`${this.baseUrl}/sua/parse`, formData)
      .pipe(tap(response => this.suaData.set(response)));
  }

  parseEmisiones(file: File): Observable<EmisionResponse> {
    const formData = new FormData();
    formData.append('file', file, file.name);

    return this.http.post<EmisionResponse>(`${this.baseUrl}/emisiones/parse`, formData)
      .pipe(tap(response => this.emisionesData.set(response)));
  }

  compare(): Observable<ComparativoResponse> {
    const sua = this.suaData();
    const emisiones = this.emisionesData();
    if (!sua || !emisiones) {
      throw new Error('Load SUA and Emisiones first.');
    }

    const payload = {
      sua: {
        patronales: sua.patronales,
        asegurados: sua.asegurados,
        movimientos: sua.movimientos,
        subtotales: sua.subtotales,
        totales: sua.totales
      },
      emisiones: {
        caratulas: emisiones.caratulas,
        mensuales: emisiones.mensuales,
        bimestrales: emisiones.bimestrales
      }
    };

    return this.http.post<ComparativoResponse>(`${this.baseUrl}/comparativo`, payload)
      .pipe(tap(response => this.comparativoData.set(response)));
  }
}
