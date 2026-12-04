import { inject } from '@angular/core';
import { HttpInterceptorFn } from '@angular/common/http';
import { MsalService } from '@azure/msal-angular';
import { from, throwError } from 'rxjs';
import { switchMap } from 'rxjs/operators';
import { apiScopes } from '../auth-config';

export const monitoringAuthInterceptor: HttpInterceptorFn = (
  request,
  next
) => {

  // Aplicar únicamente a las rutas de monitoreo
  if (
    request.url !== '/api/monitoreo' &&
    !request.url.startsWith('/api/monitoreo/')
  ) {
    return next(request);
  }

  const msal = inject(MsalService);
  const account = msal.instance.getActiveAccount();

  if (!account) {
    return throwError(
      () => new Error('No existe una sesión activa.')
    );
  }

  // Obtener o renovar el JWT silenciosamente
  return from(
    msal.instance.acquireTokenSilent({
      account,
      scopes: apiScopes
    })
  ).pipe(
    switchMap(result => {
      const authenticatedRequest = request.clone({
        setHeaders: {
          Authorization: `Bearer ${result.accessToken}`
        }
      });

      return next(authenticatedRequest);
    })
  );
};