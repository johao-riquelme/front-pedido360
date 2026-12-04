import {
  IPublicClientApplication,
  PublicClientApplication,
  InteractionType,
  Configuration
} from '@azure/msal-browser';

import {
  MsalGuardConfiguration,
  MsalInterceptorConfiguration,
  ProtectedResourceScopes
} from '@azure/msal-angular';

// URL dinámica según el dominio de ejecución
export const APP_URL = window.location.origin;

// Configuración de Microsoft Azure AD
export const msalConfig: Configuration = {
  auth: {
    clientId: 'a17cda30-9d3b-4af4-8bfe-75e8ad13aa24',
    authority: 'https://login.microsoftonline.com/fd7c1051-f107-4307-a49d-b7901ba3e873',
    redirectUri: APP_URL
  },
  cache: {
    cacheLocation: 'localStorage'
  }
};

// Permisos solicitados durante el inicio de sesión
export const loginRequest = {
  scopes: ['User.Read']
};

// Permisos de acceso al backend Pedidos360
export const apiScopes = [
  'api://a17cda30-9d3b-4af4-8bfe-75e8ad13aa24/Orders.Read'
];

// Recursos protegidos del backend
export const protectedResources = {
  ordersApi: {
    endpoint: '/api/orders',
    scopes: apiScopes
  },
  productsApi: {
    endpoint: '/api/products',
    scopes: apiScopes
  },
  paymentsApi: {
    endpoint: '/api/payments/initiate',
    scopes: apiScopes
  }
};

// Instancia de autenticación MSAL
export function MSALInstanceFactory(): IPublicClientApplication {
  return new PublicClientApplication(msalConfig);
}

// Configuración de protección de rutas
export function MSALGuardConfigFactory(): MsalGuardConfiguration {
  return {
    interactionType: InteractionType.Redirect,
    authRequest: loginRequest
  };
}

// Interceptor para enviar el JWT al backend
export function MSALInterceptorConfigFactory(): MsalInterceptorConfiguration {

  const protectedResourceMap = new Map<
    string,
    (string | ProtectedResourceScopes)[] | null
  >();

  // Pedidos
  protectedResourceMap.set(
    protectedResources.ordersApi.endpoint,
    apiScopes
  );

  protectedResourceMap.set(
    '/api/orders/*',
    apiScopes
  );

  // Administración de productos
  protectedResourceMap.set(
    protectedResources.productsApi.endpoint,
    [
      { httpMethod: 'POST', scopes: apiScopes },
      { httpMethod: 'PUT', scopes: apiScopes },
      { httpMethod: 'DELETE', scopes: apiScopes }
    ]
  );

  protectedResourceMap.set(
    '/api/products/*',
    [
      { httpMethod: 'POST', scopes: apiScopes },
      { httpMethod: 'PUT', scopes: apiScopes },
      { httpMethod: 'DELETE', scopes: apiScopes }
    ]
  );

  // Inicio de pagos Webpay
  protectedResourceMap.set(
    protectedResources.paymentsApi.endpoint,
    apiScopes
  );

  return {
    interactionType: InteractionType.Redirect,
    strictMatching: true,
    protectedResourceMap
  };
}
