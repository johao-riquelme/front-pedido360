import { inject } from '@angular/core';
import { HttpInterceptorFn } from '@angular/common/http';
import { MsalService } from '@azure/msal-angular';
import { defer, throwError } from 'rxjs';
import { switchMap } from 'rxjs/operators';
import { apiScopes } from '../auth-config';

export const monitoringAuthInterceptor: HttpInterceptorFn = (
  request,
  next
) => {

  // Aplicar solamente a los endpoints de monitoreo.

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

  // Obtener o renovar el JWT silenciosamente.
  // No iniciar redirecciones automaticas desde el monitoreo.

  return defer(() =>
    msal.instance.acquireTokenSilent({
      account,
      scopes: apiScopes
    })
  ).pipe(

    switchMap(result => {

      const currentAccount =
        msal.instance.getActiveAccount();

      // Evitar solicitudes de una cuenta anterior.

      if (
        !currentAccount ||
        currentAccount.homeAccountId !== account.homeAccountId ||
        currentAccount.localAccountId !== account.localAccountId ||
        currentAccount.tenantId !== account.tenantId
      ) {
        return throwError(
          () => new Error(
            'La sesión cambió durante la autenticación.'
          )
        );
      }

      if (
        typeof result.accessToken !== 'string' ||
        !result.accessToken.trim()
      ) {
        return throwError(
          () => new Error(
            'Microsoft no proporcionó un token de acceso válido.'
          )
        );
      }

      const authenticatedRequest = request.clone({
        setHeaders: {
          Authorization: `Bearer ${result.accessToken}`
        }
      });

      return next(authenticatedRequest);
    })
  );
};
