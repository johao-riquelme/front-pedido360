import { Routes } from '@angular/router';

export const routes: Routes = [
  {
    path: '',
    pathMatch: 'full',
    children: []
  },
  {
    path: 'customer',
    pathMatch: 'full',
    children: []
  },
  {
    path: '**',
    redirectTo: 'customer'
  }
];
