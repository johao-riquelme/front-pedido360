import { TestBed } from '@angular/core/testing';

import {
  HttpClient,
  HTTP_INTERCEPTORS,
  provideHttpClient,
  withInterceptors,
  withInterceptorsFromDi
} from '@angular/common/http';

import {
  HttpTestingController,
  provideHttpClientTesting
} from '@angular/common/http/testing';

import { provideRouter } from '@angular/router';

import {
  MsalService,
  MsalBroadcastService,
  MsalInterceptor,
  MSAL_INTERCEPTOR_CONFIG
} from '@azure/msal-angular';

import {
  AccountInfo,
  InteractionStatus
} from '@azure/msal-browser';

import {
  beforeEach,
  afterEach,
  describe,
  expect,
  it,
  vi
} from 'vitest';

import { firstValueFrom, of } from 'rxjs';

import {
  apiScopes,
  MSALInterceptorConfigFactory
} from '../auth-config';

import {
  monitoringAuthInterceptor
} from './monitoring-auth.interceptor';

describe('Auth Interceptors', () => {

  let http: HttpClient;
  let httpMock: HttpTestingController;

  let activeAccount: AccountInfo | null;

  const token = 'token-simulado-pedidos360';

  function createAccount(id = 'test'): AccountInfo {

    return {
      homeAccountId: `${id}-home`,
      localAccountId: `${id}-local`,
      tenantId: 'test-tenant',
      environment: 'login.microsoftonline.com',
      username: `${id}@example.com`,
      name: 'Usuario de prueba',
      idTokenClaims: {
        roles: ['Admin']
      }
    };
  }

  const logger = {
    verbose: vi.fn(),
    verbosePii: vi.fn(),
    info: vi.fn(),
    infoPii: vi.fn(),
    warning: vi.fn(),
    warningPii: vi.fn(),
    error: vi.fn(),
    errorPii: vi.fn(),
    trace: vi.fn(),
    tracePii: vi.fn()
  };

  const browserSilent = vi.fn(
    async () => ({ accessToken: token })
  );

  const angularSilent = vi.fn(
    () => of({ accessToken: token })
  );

  const msalMock = {

    instance: {

      getActiveAccount: vi.fn(() => activeAccount),

      getAllAccounts: vi.fn(() =>
        activeAccount ? [activeAccount] : []
      ),

      acquireTokenSilent: browserSilent
    },

    getLogger: vi.fn(() => logger),

    acquireTokenSilent: angularSilent
  };

  beforeEach(() => {

    vi.clearAllMocks();

    activeAccount = createAccount();

    browserSilent.mockReset()
      .mockResolvedValue({ accessToken: token });

    angularSilent.mockReset()
      .mockReturnValue(of({ accessToken: token }));

    TestBed.configureTestingModule({

      providers: [

        provideRouter([]),

        provideHttpClient(
          withInterceptors([
            monitoringAuthInterceptor
          ]),
          withInterceptorsFromDi()
        ),

        provideHttpClientTesting(),

        {
          provide: MsalService,
          useValue: msalMock
        },

        {
          provide: MsalBroadcastService,
          useValue: {
            inProgress$: of(InteractionStatus.None)
          }
        },

        {
          provide: MSAL_INTERCEPTOR_CONFIG,
          useFactory: MSALInterceptorConfigFactory
        },

        {
          provide: HTTP_INTERCEPTORS,
          useClass: MsalInterceptor,
          multi: true
        }
      ]
    });

    http = TestBed.inject(HttpClient);

    httpMock = TestBed.inject(
      HttpTestingController
    );
  });

  afterEach(() => {
    httpMock.verify();
  });

  function verifyRequest(
    method: string,
    url: string,
    authenticated = true
  ): void {

    http.request(method, url).subscribe();

    const req = httpMock.expectOne({
      method,
      url
    });

    if (authenticated) {

      expect(
        req.request.headers.get('Authorization')
      ).toBe(`Bearer ${token}`);

    } else {

      expect(
        req.request.headers.has('Authorization')
      ).toBe(false);
    }

    req.flush({});
  }

  it('debe enviar JWT en las operaciones de pedidos', () => {

    verifyRequest('GET', '/api/orders');

    verifyRequest('POST', '/api/orders');

    verifyRequest('PUT', '/api/orders/1');

    verifyRequest('PUT', '/api/orders/1/status');

    verifyRequest('DELETE', '/api/orders/1');

    expect(angularSilent)
      .toHaveBeenCalledTimes(5);

    expect(angularSilent)
      .toHaveBeenCalledWith(
        expect.objectContaining({
          account: activeAccount,
          scopes: apiScopes
        })
      );
  });

  it('debe enviar JWT en la administracion de productos', () => {

    verifyRequest('POST', '/api/products');

    verifyRequest('PUT', '/api/products/1');

    verifyRequest('DELETE', '/api/products/1');

    expect(angularSilent)
      .toHaveBeenCalledTimes(3);
  });

  it('debe enviar JWT al iniciar un pago Webpay', () => {

    verifyRequest(
      'POST',
      '/api/payments/initiate'
    );

    expect(angularSilent)
      .toHaveBeenCalledTimes(1);
  });

  it('no debe enviar JWT a recursos publicos o externos', () => {

    verifyRequest(
      'GET',
      '/api/products',
      false
    );

    verifyRequest(
      'GET',
      '/assets/test.json',
      false
    );

    verifyRequest(
      'GET',
      'https://example.com/api/orders',
      false
    );

    expect(angularSilent)
      .not.toHaveBeenCalled();

    expect(browserSilent)
      .not.toHaveBeenCalled();
  });

  it('debe enviar JWT en las solicitudes de monitoreo', async () => {

    const pending = firstValueFrom(
      http.get('/api/monitoreo/test')
    );

    const req = await vi.waitFor(() =>
      httpMock.expectOne(
        '/api/monitoreo/test'
      )
    );

    expect(
      req.request.headers.get('Authorization')
    ).toBe(`Bearer ${token}`);

    expect(browserSilent)
      .toHaveBeenCalledWith({
        account: activeAccount,
        scopes: apiScopes
      });

    req.flush({ ok: true });

    await expect(pending)
      .resolves.toEqual({ ok: true });
  });

  it('debe bloquear el monitoreo sin sesion activa', async () => {

    activeAccount = null;

    await expect(
      firstValueFrom(
        http.get('/api/monitoreo/test')
      )
    ).rejects.toThrow(
      'No existe una sesión activa'
    );

    httpMock.expectNone('/api/monitoreo/test');

    expect(browserSilent)
      .not.toHaveBeenCalled();
  });

  it('debe bloquear el monitoreo si falla la obtencion del token', async () => {

    browserSilent.mockRejectedValueOnce(
      new Error('Token vencido simulado')
    );

    await expect(
      firstValueFrom(
        http.get('/api/monitoreo/test')
      )
    ).rejects.toThrow(
      'Token vencido simulado'
    );

    httpMock.expectNone('/api/monitoreo/test');
  });

  it('debe bloquear el monitoreo si cambia la cuenta activa', async () => {

    let resolveToken!: (
      value: { accessToken: string }
    ) => void;

    const tokenPromise = new Promise<{
      accessToken: string
    }>(resolve => {
      resolveToken = resolve;
    });

    browserSilent.mockReturnValueOnce(
      tokenPromise
    );

    const pending = firstValueFrom(
      http.get('/api/monitoreo/test')
    );

    activeAccount = createAccount(
      'otra-cuenta'
    );

    resolveToken({
      accessToken: token
    });

    await expect(pending)
      .rejects.toThrow(
        'La sesión cambió'
      );

    httpMock.expectNone('/api/monitoreo/test');
  });

  it('debe bloquear el monitoreo si el token esta vacio', async () => {

    browserSilent.mockResolvedValueOnce({
      accessToken: ''
    });

    await expect(
      firstValueFrom(
        http.get('/api/monitoreo/test')
      )
    ).rejects.toThrow(
      'token de acceso válido'
    );

    httpMock.expectNone('/api/monitoreo/test');
  });

  it('no debe repetir solicitudes rechazadas con 401 o 403', async () => {

    for (const status of [401, 403]) {

      const pending = firstValueFrom(
        http.post('/api/orders', {
          cliente: 'Empresa de prueba',
          monto: 10000
        })
      );

      const req = httpMock.expectOne({
        method: 'POST',
        url: '/api/orders'
      });

      req.flush(
        { error: 'Acceso rechazado' },
        {
          status,
          statusText: status === 401
            ? 'Unauthorized'
            : 'Forbidden'
        }
      );

      await expect(pending)
        .rejects.toMatchObject({ status });

      httpMock.expectNone('/api/orders');
    }

    expect(angularSilent)
      .toHaveBeenCalledTimes(2);
  });

});
