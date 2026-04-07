import { Component, computed, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { finalize } from 'rxjs';
import { ApiService } from '../../core/api.service';
import { DataTableComponent } from '../../shared/components/data-table/data-table.component';

@Component({
  selector: 'app-comparativo-page',
  standalone: true,
  imports: [CommonModule, DataTableComponent],
  template: `
    <div class="card panel-card mb-4">
      <div class="card-body d-flex justify-content-between align-items-center flex-wrap gap-3">
        <div>
          <h5 class="mb-1">Comparative analysis</h5>
          <p class="text-muted mb-0">Load SUA and Emisiones first, then run the comparison.</p>
        </div>
        <button class="btn btn-primary" [disabled]="!canCompare() || loading()" (click)="compare()">Run comparison</button>
      </div>
    </div>

    <div class="alert alert-warning" *ngIf="!canCompare()">You still need both datasets before comparing.</div>
    <div class="alert alert-info" *ngIf="loading()">Generating comparative data...</div>
    <div class="alert alert-danger" *ngIf="error()">{{ error() }}</div>

    <ng-container *ngIf="api.comparativoData() as data">
      <div class="row g-3 mb-4">
        <div class="col-md-3" *ngFor="let metric of metrics(data.summary)">
          <div class="card panel-card"><div class="card-body"><div class="text-muted small">{{ metric.label }}</div><div class="fs-4 fw-semibold">{{ metric.value }}</div></div></div>
        </div>
      </div>
      <app-data-table title="Generales" [rows]="data.generales" />
      <app-data-table title="Trabajadores" [rows]="data.trabajadores" />
      <app-data-table title="Movimientos" [rows]="data.movimientos" />
    </ng-container>
  `
})
export class ComparativoPageComponent {
  loading = signal(false);
  error = signal('');
  canCompare = computed(() => !!this.api.suaData() && !!this.api.emisionesData());

  constructor(public readonly api: ApiService) {}

  compare(): void {
    this.loading.set(true);
    this.error.set('');
    this.api.compare().pipe(finalize(() => this.loading.set(false))).subscribe({
      error: err => this.error.set(err?.error ?? 'Unable to generate comparative data.')
    });
  }

  metrics(summary: Record<string, number>): { label: string; value: number }[] {
    return Object.entries(summary).map(([label, value]) => ({ label, value }));
  }
}
