import { Component, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { finalize } from 'rxjs';
import { ApiService } from '../../core/api.service';
import { FileUploadComponent } from '../../shared/components/file-upload/file-upload.component';
import { DataTableComponent } from '../../shared/components/data-table/data-table.component';

@Component({
  selector: 'app-emisiones-page',
  standalone: true,
  imports: [CommonModule, FileUploadComponent, DataTableComponent],
  template: `
    <app-file-upload title="Upload Emisiones file" accept=".xls" (fileSelected)="load($event)" />

    <div class="alert alert-info" *ngIf="loading()">Processing Emisiones file...</div>
    <div class="alert alert-danger" *ngIf="error()">{{ error() }}</div>

    <ng-container *ngIf="api.emisionesData() as data">
      <div class="row g-3 mb-4">
        <div class="col-md-3" *ngFor="let metric of metrics(data.summary)">
          <div class="card panel-card"><div class="card-body"><div class="text-muted small">{{ metric.label }}</div><div class="fs-4 fw-semibold">{{ metric.value }}</div></div></div>
        </div>
      </div>

      <app-data-table title="Caratulas" [rows]="data.caratulas" />
      <app-data-table title="Mensuales" [rows]="data.mensuales" />
      <app-data-table title="Bimestrales" [rows]="data.bimestrales" />
    </ng-container>
  `
})
export class EmisionesPageComponent {
  loading = signal(false);
  error = signal('');

  constructor(public readonly api: ApiService) {}

  load(file: File): void {
    this.loading.set(true);
    this.error.set('');
    this.api.parseEmisiones(file).pipe(finalize(() => this.loading.set(false))).subscribe({
      error: err => this.error.set(err?.error ?? 'Unable to process Emisiones file.')
    });
  }

  metrics(summary: Record<string, number>): { label: string; value: number }[] {
    return Object.entries(summary).map(([label, value]) => ({ label, value }));
  }
}
