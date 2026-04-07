import { Component, Input, computed } from '@angular/core';
import { CommonModule } from '@angular/common';

@Component({
  selector: 'app-data-table',
  standalone: true,
  imports: [CommonModule],
  template: `
    <div class="card panel-card mb-4">
      <div class="card-body">
        <div class="d-flex justify-content-between align-items-center mb-3">
          <h5 class="mb-0">{{ title }}</h5>
          <span class="badge text-bg-light">{{ rows.length }} rows</span>
        </div>

        <div class="table-wrap" *ngIf="rows.length; else emptyState">
          <table class="table table-sm table-striped align-middle">
            <thead>
              <tr>
                <th *ngFor="let column of columns()">{{ column }}</th>
              </tr>
            </thead>
            <tbody>
              <tr *ngFor="let row of rows">
                <td *ngFor="let column of columns()">{{ formatValue(row[column]) }}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <ng-template #emptyState>
      <p class="text-muted mb-0">No data loaded yet.</p>
    </ng-template>
  `
})
export class DataTableComponent {
  @Input({ required: true }) title = '';
  @Input({ required: true }) rows: Record<string, unknown>[] = [];

  columns = computed(() => this.rows.length ? Object.keys(this.rows[0]) : []);

  formatValue(value: unknown): string {
    if (value === null || value === undefined) return '';
    if (typeof value === 'object') return JSON.stringify(value);
    return String(value);
  }
}
