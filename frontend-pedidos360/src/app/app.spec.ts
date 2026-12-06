import { ComponentFixture, TestBed } from '@angular/core/testing';
import { provideHttpClient } from '@angular/common/http';
import { provideHttpClientTesting } from '@angular/common/http/testing';
import { MsalService, MsalBroadcastService } from '@azure/msal-angular';
import { AccountInfo, InteractionStatus } from '@azure/msal-browser';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { of, Subject, throwError } from 'rxjs';

import { App } from './app';
import { OrdersService } from './services/orders.service';

describe('App', () => {

  let fixture: ComponentFixture<App>;
  let component: App;
  let activeAccount: AccountInfo | null;

  const sessionEvents = new Subject<unknown>();

  const ordersMock = {
    getOrders: vi.fn<OrdersService['getOrders']>(() => of([])),
    getProducts: vi.fn(() => of([])),
    createOrder: vi.fn<OrdersService['createOrder']>(),
    createProduct: vi.fn<OrdersService['createProduct']>()
  };

  const msalMock = {
    instance: {
      initialize: vi.fn(async () => undefined),

      getActiveAccount: vi.fn(() => activeAccount),

      getAllAccounts: vi.fn(() =>
        activeAccount ? [activeAccount] : []
      ),

      setActiveAccount: vi.fn((account: AccountInfo | null) => {
        activeAccount = account;
      })
    },

    handleRedirectObservable: vi.fn(() => of(null)),
    loginRedirect: vi.fn(() => of(undefined)),
    logoutRedirect: vi.fn(() => of(undefined))
  };

  function createAccount(roles: string[]): AccountInfo {

    return {
      homeAccountId: 'test-home-account',
      localAccountId: 'test-local-account',
      tenantId: 'test-tenant',
      environment: 'login.microsoftonline.com',
      username: 'usuario@example.com',
      name: 'Usuario de prueba',
      idTokenClaims: {
        roles
      }
    };
  }

  beforeEach(async () => {

    vi.clearAllMocks();
    activeAccount = null;

    await TestBed.configureTestingModule({
      imports: [App],

      providers: [
        provideHttpClient(),
        provideHttpClientTesting(),

        {
          provide: MsalService,
          useValue: msalMock
        },

        {
          provide: MsalBroadcastService,
          useValue: {
            inProgress$: of(InteractionStatus.None),
            msalSubject$: sessionEvents.asObservable()
          }
        },

        {
          provide: OrdersService,
          useValue: ordersMock
        }
      ]
    }).compileComponents();

    fixture = TestBed.createComponent(App);
    component = fixture.componentInstance;
  });

  async function initializeApp(): Promise<void> {

    fixture.detectChanges();

    await fixture.whenStable();

    await vi.waitFor(() => {
      expect(
        msalMock.instance.getAllAccounts
      ).toHaveBeenCalled();
    });

    fixture.detectChanges();
  }

  it('debe crear la aplicación', async () => {

    await initializeApp();

    expect(component).toBeTruthy();
  });

  it('no debe consultar pedidos sin sesión activa', async () => {

    await initializeApp();

    expect(component.isLoggedIn).toBe(false);
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(false);

    expect(ordersMock.getOrders).not.toHaveBeenCalled();
  });

  it('debe reconocer el rol Admin', async () => {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    expect(component.isLoggedIn).toBe(true);
    expect(component.userRole).toBe('Admin');
    expect(component.isAdmin).toBe(true);
    expect(component.canManageOrders).toBe(true);

    expect(ordersMock.getOrders).toHaveBeenCalled();
  });

  it('debe limitar los permisos del Operador', async () => {

    activeAccount = createAccount(['Operador']);

    await initializeApp();

    expect(component.userRole).toBe('Operador');
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(true);

    component.setTab('catalog');

    expect(component.activeTab).toBe('orders');

    component.setTab('reports');

    expect(component.activeTab).toBe('orders');
  });

  it('debe reconocer el rol Cliente', async () => {

    activeAccount = createAccount(['Cliente']);

    await initializeApp();

    expect(component.userRole).toBe('Cliente');
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(false);
    expect(component.activeTab).toBe('store');
  });

  it('debe restringir cuentas sin roles autorizados', async () => {

    activeAccount = createAccount([]);

    await initializeApp();

    expect(component.userRole).toBe('Sin rol');
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(false);

    expect(ordersMock.getOrders).not.toHaveBeenCalled();
  });

  async function prepareAdminForms(): Promise<void> {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    component.products = [{
      id: 1,
      nombre: 'Teclado',
      categoria: 'Tecnologia',
      precio: 10000,
      stock: 10
    }];

    component.newCliente = 'Empresa de prueba';
    component.selectedProductId = 1;
    component.selectedCantidad = 2;

    component.newProdNombre = 'Mouse';
    component.newProdCategoria = 'Tecnologia';
    component.newProdPrecio = 5000;
    component.newProdStock = 20;
    component.newProdImagenUrl = '';
    component.newProdDescripcion = 'Producto de prueba';
  }

  it('debe impedir la creacion simultanea de pedidos', async () => {

    await prepareAdminForms();

    const request = new Subject<never>();

    ordersMock.createOrder.mockReturnValueOnce(request);

    component.createOrder();

    expect(component.isSavingOrder).toBe(true);
    expect(component.isMutationBusy).toBe(true);

    component.createOrder();

    expect(ordersMock.createOrder).toHaveBeenCalledTimes(1);

    request.complete();

    expect(component.isSavingOrder).toBe(false);
    expect(component.isMutationBusy).toBe(false);
  });

  it('debe impedir la creacion simultanea de productos', async () => {

    await prepareAdminForms();

    const request = new Subject<never>();

    ordersMock.createProduct.mockReturnValueOnce(request);

    component.createProduct();

    expect(component.isSavingProduct).toBe(true);
    expect(component.isMutationBusy).toBe(true);

    component.createProduct();

    expect(ordersMock.createProduct).toHaveBeenCalledTimes(1);

    request.complete();

    expect(component.isSavingProduct).toBe(false);
    expect(component.isMutationBusy).toBe(false);
  });

  it('debe impedir operaciones administrativas simultaneas', async () => {

    await prepareAdminForms();

    const request = new Subject<never>();

    ordersMock.createOrder.mockReturnValueOnce(request);

    component.createOrder();

    expect(component.isMutationBusy).toBe(true);

    component.createProduct();

    expect(ordersMock.createOrder).toHaveBeenCalledTimes(1);

    expect(ordersMock.createProduct).not.toHaveBeenCalled();

    request.complete();

    expect(component.isMutationBusy).toBe(false);
  });

  it('debe liberar el bloqueo cuando falla una solicitud', async () => {

    await prepareAdminForms();

    const request = new Subject<never>();

    ordersMock.createOrder.mockReturnValueOnce(request);

    const consoleError = vi.spyOn(console, 'error')
      .mockImplementation(() => undefined);

    try {

      component.createOrder();

      expect(component.isMutationBusy).toBe(true);

      request.error(new Error('Error simulado del servidor'));

      expect(component.isSavingOrder).toBe(false);
      expect(component.isMutationBusy).toBe(false);
      expect(component.errorMessage).toBeTruthy();

      const retry = new Subject<never>();

      ordersMock.createOrder.mockReturnValueOnce(retry);

      component.createOrder();

      expect(ordersMock.createOrder).toHaveBeenCalledTimes(2);

      retry.complete();

      expect(component.isMutationBusy).toBe(false);

    } finally {

      consoleError.mockRestore();

    }
  });

  afterEach(() => {

    component.toastService.cerrar();

    vi.restoreAllMocks();

  });

  it('debe notificar errores al inicializar Microsoft', async () => {

    vi.spyOn(console, 'error')
      .mockImplementation(() => undefined);

    msalMock.instance.initialize.mockRejectedValueOnce(
      new Error('Error simulado de Microsoft')
    );

    fixture.detectChanges();

    await vi.waitFor(() => {

      const toast = component.toastService.notificacion();

      expect(toast?.tipo).toBe('error');

      expect(toast?.titulo).toBe(
        'Error de autenticacion'
      );

    });

    expect(component.canManageOrders).toBe(false);

    expect(ordersMock.getOrders).not.toHaveBeenCalled();
  });

  it('debe notificar errores al iniciar sesion', async () => {

    await initializeApp();

    vi.spyOn(console, 'error')
      .mockImplementation(() => undefined);

    msalMock.loginRedirect.mockReturnValueOnce(
      throwError(() => new Error('Error simulado de login'))
    );

    component.login();

    const toast = component.toastService.notificacion();

    expect(msalMock.loginRedirect).toHaveBeenCalledTimes(1);

    expect(toast?.tipo).toBe('error');

    expect(toast?.titulo).toBe(
      'Error al iniciar sesion'
    );
  });

  it('debe notificar errores al cerrar sesion', async () => {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    vi.spyOn(console, 'error')
      .mockImplementation(() => undefined);

    msalMock.logoutRedirect.mockReturnValueOnce(
      throwError(() => new Error('Error simulado de logout'))
    );

    component.logout();

    const toast = component.toastService.notificacion();

    expect(msalMock.logoutRedirect).toHaveBeenCalledTimes(1);

    expect(toast?.tipo).toBe('error');

    expect(toast?.titulo).toBe(
      'Error al cerrar sesion'
    );
  });

  it('debe notificar la creacion exitosa de un producto', async () => {

    await prepareAdminForms();

    ordersMock.createProduct.mockReturnValueOnce(of({
      id: 2,
      nombre: 'Mouse',
      categoria: 'Tecnologia',
      precio: 5000,
      stock: 20
    }));

    component.createProduct();

    const toast = component.toastService.notificacion();

    expect(ordersMock.createProduct).toHaveBeenCalledTimes(1);

    expect(toast?.tipo).toBe('success');

    expect(toast?.titulo).toBe(
      'Producto creado'
    );

    expect(component.isMutationBusy).toBe(false);
  });

  it('debe notificar errores al consultar pedidos', async () => {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    vi.spyOn(console, 'error')
      .mockImplementation(() => undefined);

    ordersMock.getOrders.mockReturnValueOnce(
      throwError(() => new Error('Error simulado de API'))
    );

    component.loadOrders();

    const toast = component.toastService.notificacion();

    expect(toast?.tipo).toBe('error');

    expect(toast?.titulo).toBe(
      'Error al cargar pedidos'
    );
  });

  it('debe limpiar los datos al cambiar de cuenta administrativa', async () => {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    component.orders = [{
      id: 1,
      cliente: 'Empresa de prueba',
      monto: 10000,
      estado: 'CREADO'
    }];

    component.products = [{
      id: 1,
      nombre: 'Teclado',
      categoria: 'Tecnologia',
      precio: 10000,
      stock: 5
    }];

    activeAccount = {
      ...createAccount(['Admin']),
      homeAccountId: 'otra-cuenta',
      localAccountId: 'otro-usuario'
    };

    sessionEvents.next(undefined);

    expect(component.isLoggedIn).toBe(false);
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(false);

    expect(component.orders).toEqual([]);
    expect(component.products).toEqual([]);
    expect(component.sessionAuditLogs).toEqual([]);

    component.checkAccount();

    expect(component.isLoggedIn).toBe(false);
  });

  it('debe invalidar la sesion cuando cambian los permisos', async () => {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    expect(component.isAdmin).toBe(true);

    activeAccount = createAccount(['Operador']);

    sessionEvents.next(undefined);

    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(false);
    expect(component.isCustomer).toBe(false);

    expect(component.isLoggedIn).toBe(false);
  });

  it('debe ignorar respuestas tardias de pedidos de otra sesion', async () => {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    const response = new Subject<
      import('./models/order.model').Order[]
    >();

    ordersMock.getOrders.mockReturnValueOnce(
      response.asObservable()
    );

    component.loadOrders();

    activeAccount = null;

    sessionEvents.next(undefined);

    response.next([{
      id: 99,
      cliente: 'Empresa de la sesion anterior',
      monto: 50000,
      estado: 'CREADO'
    }]);

    response.complete();

    expect(component.orders).toEqual([]);

    expect(component.canManageOrders).toBe(false);
  });

  it('debe limpiar los datos al completar el cierre de sesion', async () => {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    component.orders = [{
      id: 1,
      cliente: 'Empresa de prueba',
      monto: 10000,
      estado: 'CREADO'
    }];

    msalMock.logoutRedirect.mockReturnValueOnce(
      of(undefined)
    );

    component.logout();

    expect(msalMock.logoutRedirect)
      .toHaveBeenCalledTimes(1);

    expect(component.isLoggedIn).toBe(false);
    expect(component.isAdmin).toBe(false);

    expect(component.orders).toEqual([]);
    expect(component.userEmail).toBe('');
  });
});
