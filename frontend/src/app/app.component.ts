import { Component } from '@angular/core';
import { RouterLink, RouterLinkActive, RouterOutlet } from '@angular/router';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [RouterOutlet, RouterLink, RouterLinkActive],
  template: `
    <div class="container-fluid nav-shell">
      <div class="row min-vh-100">
        <aside class="col-12 col-lg-2 bg-white border-end py-4 px-3">
          <h4 class="mb-4">Confronta</h4>
          <div class="nav flex-column gap-2">
            <a class="nav-link sidebar-link rounded" routerLink="/sua" routerLinkActive="active">SUA</a>
            <a class="nav-link sidebar-link rounded" routerLink="/emisiones" routerLinkActive="active">Emisiones</a>
            <a class="nav-link sidebar-link rounded" routerLink="/comparativo" routerLinkActive="active">Comparativo</a>
          </div>
        </aside>
        <main class="col-12 col-lg-10 p-4">
          <router-outlet></router-outlet>
        </main>
      </div>
    </div>
  `
})
export class AppComponent {}
