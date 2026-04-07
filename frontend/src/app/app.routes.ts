import { Routes } from '@angular/router';
import { SuaPageComponent } from './features/sua/sua-page.component';
import { EmisionesPageComponent } from './features/emisiones/emisiones-page.component';
import { ComparativoPageComponent } from './features/comparativo/comparativo-page.component';

export const appRoutes: Routes = [
  { path: '', pathMatch: 'full', redirectTo: 'sua' },
  { path: 'sua', component: SuaPageComponent },
  { path: 'emisiones', component: EmisionesPageComponent },
  { path: 'comparativo', component: ComparativoPageComponent }
];
