import { Component, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { finalize } from 'rxjs';
import { ApiService } from '../../core/api.service';
import { FileUploadComponent } from '../../shared/components/file-upload/file-upload.component';
import { DataTableComponent } from '../../shared/components/data-table/data-table.component';

@Component({
  selector: 'app-sua-page',
  standalone: true,
  imports: [CommonModule, FileUploadComponent, DataTableComponent],
  template: `
    <app-file-upload title="Upload SUA file" accept=".sua" (fileSelected)="load($event)" />

    <div class="alert alert-info" *ngIf="loading()">Processing SUA file...</div>
    <div class="alert alert-danger" *ngIf="error()">{{ error() }}</div>

    <ng-container *ngIf="api.suaData() as data">
      <div class="row g-3 mb-4">
        <div class="col-md-2" *ngFor="let metric of metrics(data.summary)">
          <div class="card panel-card"><div class="card-body"><div class="text-muted small">{{ metric.label }}</div><div class="fs-4 fw-semibold">{{ metric.value }}</div></div></div>
        </div>
      </div>

      <app-data-table title="Patronales" [rows]="data.patronales" />
      <app-data-table title="Asegurados" [rows]="data.asegurados" />
      <app-data-table title="Movimientos" [rows]="data.movimientos" />
      <app-data-table title="Subtotales" [rows]="data.subtotales" />
      <app-data-table title="Totales" [rows]="data.totales" />
    </ng-container>
  `
})
export class SuaPageComponent {
  loading = signal(false);
  error = signal('');

  constructor(public readonly api: ApiService) {}

  load(file: File): void {
    this.loading.set(true);
    this.error.set('');
    this.api.parseSua(file).pipe(finalize(() => this.loading.set(false))).subscribe({
      error: err => this.error.set(err?.error ?? 'Unable to process SUA file.')
    });
  }

  metrics(summary: Record<string, number>): { label: string; value: number }[] {
    return Object.entries(summary).map(([label, value]) => ({ label, value }));
  }
}
