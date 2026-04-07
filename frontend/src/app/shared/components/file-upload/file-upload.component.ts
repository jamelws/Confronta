import { Component, EventEmitter, Input, Output } from '@angular/core';
import { CommonModule } from '@angular/common';

@Component({
  selector: 'app-file-upload',
  standalone: true,
  imports: [CommonModule],
  template: `
    <div class="card panel-card mb-4">
      <div class="card-body d-flex flex-column flex-md-row align-items-md-center gap-3">
        <div class="flex-grow-1">
          <h5 class="card-title mb-1">{{ title }}</h5>
          <p class="text-muted mb-0">Accepted: {{ accept }}</p>
        </div>
        <input class="form-control" type="file" [accept]="accept" (change)="onFileSelected($event)" />
      </div>
    </div>
  `
})
export class FileUploadComponent {
  @Input({ required: true }) title = '';
  @Input({ required: true }) accept = '';
  @Output() fileSelected = new EventEmitter<File>();

  onFileSelected(event: Event): void {
    const input = event.target as HTMLInputElement;
    const file = input.files?.item(0);
    if (file) this.fileSelected.emit(file);
  }
}
