import { ComponentFixture, TestBed } from '@angular/core/testing';
import { provideHttpClient } from '@angular/common/http';
import { provideHttpClientTesting } from '@angular/common/http/testing';
import { MsalService } from '@azure/msal-angular';
import { AccountInfo } from '@azure/msal-browser';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { of, Subject, throwError } from 'rxjs';

import { CustomerViewComponent } from './customer-view';
import { OrdersService } from '../../services/orders.service';
import { PaymentService } from '../../services/payment.service';

describe('CustomerViewComponent', () => {

  let fixture: ComponentFixture<CustomerViewComponent>;
  let component: CustomerViewComponent;
  let activeAccount: AccountInfo | null;

  const ordersMock = {
    getOrders: vi.fn(() => of([])),
    getProducts: vi.fn<OrdersService['getProducts']>(() => of([])),
    createOrder: vi.fn<OrdersService['createOrder']>()
  };

  const paymentMock = {
    initiateWebpay: vi.fn<PaymentService['initiateWebpay']>(),
    redirectToWebpay: vi.fn<PaymentService['redirectToWebpay']>()
  };

  const msalMock = {
    instance: {
      getActiveAccount: vi.fn(() => activeAccount)
    }
  };

  beforeEach(async () => {

    vi.clearAllMocks();

    ordersMock.getProducts.mockReset().mockReturnValue(of([]));
    ordersMock.createOrder.mockReset();

    paymentMock.initiateWebpay.mockReset();
    paymentMock.redirectToWebpay.mockReset();

    window.sessionStorage.clear();
    window.localStorage.clear();

    activeAccount = null;

    await TestBed.configureTestingModule({
      imports: [CustomerViewComponent],

      providers: [
        provideHttpClient(),
        provideHttpClientTesting(),

        {
          provide: MsalService,
          useValue: msalMock
        },

        {
          provide: OrdersService,
          useValue: ordersMock
        },
        {
          provide: PaymentService,
          useValue: paymentMock
        }
      ]
    }).compileComponents();

    fixture = TestBed.createComponent(CustomerViewComponent);
    component = fixture.componentInstance;
  });

  it('debe crear el componente', () => {

    fixture.detectChanges();

    expect(component).toBeTruthy();
  });

  it('debe iniciar con el carrito vacío', () => {

    fixture.detectChanges();

    expect(component.cart()).toEqual([]);
    expect(component.totalItemsCount()).toBe(0);
    expect(component.totalAmount()).toBe(0);
  });

  it('debe impedir consultas sin sesión activa', () => {

    fixture.detectChanges();

    expect(component.errorMessage()).toContain(
      'No existe una sesión activa'
    );

    expect(ordersMock.getProducts).not.toHaveBeenCalled();
    expect(ordersMock.getOrders).not.toHaveBeenCalled();
  });

  it('debe cargar los datos con una sesión activa', () => {

    activeAccount = {
      homeAccountId: 'customer-test-home',
      localAccountId: 'customer-test-local',
      tenantId: 'test-tenant',
      environment: 'login.microsoftonline.com',
      username: 'cliente@example.com',
      name: 'Cliente de prueba',
      idTokenClaims: {
        roles: ['Cliente']
      }
    };

    fixture.detectChanges();

    expect(ordersMock.getProducts).toHaveBeenCalled();
    expect(ordersMock.getOrders).toHaveBeenCalled();
  });

  afterEach(() => {

    window.sessionStorage.clear();
    window.localStorage.clear();

  });

  function prepareCustomerCheckout(): void {

    activeAccount = {
      homeAccountId: 'checkout-test-home',
      localAccountId: 'checkout-test-local',
      tenantId: 'test-tenant',
      environment: 'login.microsoftonline.com',
      username: 'checkout@example.com',
      name: 'Cliente de prueba',
      idTokenClaims: {
        roles: ['Cliente']
      }
    };

    const product = {
      id: 1,
      nombre: 'Teclado',
      categoria: 'Tecnologia',
      precio: 10000,
      stock: 10,
      descripcion: 'Producto de prueba',
      imagenUrl: 'https://example.com/teclado.png'
    };

    ordersMock.getProducts.mockReturnValue(of([product]));

    fixture.detectChanges();

    component.empresaNombre.set('Empresa de prueba');

    component.cart.set([{
      product: component.products()[0],
      quantity: 2
    }]);
  }

  it('debe impedir iniciar dos compras simultaneas', async () => {

    prepareCustomerCheckout();

    const request = new Subject<never>();

    ordersMock.createOrder.mockReturnValueOnce(request);

    const consoleError = vi.spyOn(console, 'error')
      .mockImplementation(() => undefined);

    try {

      component.payWithWebpay();

      expect(component.loading()).toBe(true);

      component.payWithWebpay();

      expect(ordersMock.createOrder).toHaveBeenCalledTimes(1);

      expect(paymentMock.initiateWebpay).not.toHaveBeenCalled();

      request.error(new Error('Respuesta de creacion no confirmada'));

      await vi.waitFor(() => {

        expect(component.loading()).toBe(false);
        expect(component.paymentPending()).toBe(true);

      });

      component.payWithWebpay();

      expect(ordersMock.createOrder).toHaveBeenCalledTimes(1);

    } finally {

      consoleError.mockRestore();

    }
  });

  it('debe conservar el pedido cuando falla Webpay', async () => {

    prepareCustomerCheckout();

    ordersMock.createOrder.mockReturnValueOnce(of({
      id: 42,
      cliente: 'Empresa de prueba',
      monto: 20000,
      estado: 'CREADO'
    }));

    paymentMock.initiateWebpay.mockReturnValueOnce(
      throwError(() => new Error('Error simulado de Webpay'))
    );

    const consoleError = vi.spyOn(console, 'error')
      .mockImplementation(() => undefined);

    try {

      component.payWithWebpay();

      await vi.waitFor(() => {

        expect(paymentMock.initiateWebpay)
          .toHaveBeenCalledTimes(1);

        expect(component.loading()).toBe(false);
        expect(component.paymentPending()).toBe(true);

      });

      expect(component.lastOrderId()).toBe(42);

      expect(component.cart().length).toBe(1);

      expect(component.totalAmount()).toBe(20000);

      expect(component.orderSuccess()).toBe(false);

      const keys = Array.from(
        { length: window.sessionStorage.length },
        (_, index) => window.sessionStorage.key(index)
      );

      const pendingKey = keys.find(key =>
        key?.startsWith('pedidos360_orden_webpay_pendiente:')
      );

      expect(pendingKey).toBeTruthy();

      expect(
        window.sessionStorage.getItem(pendingKey!)
      ).toBe('42');

      component.payWithWebpay();

      expect(ordersMock.createOrder).toHaveBeenCalledTimes(1);

      expect(paymentMock.redirectToWebpay)
        .not.toHaveBeenCalled();

    } finally {

      consoleError.mockRestore();

    }
  });

  it('debe bloquear compras cuando existe un pago pendiente', () => {

    prepareCustomerCheckout();

    component.paymentPending.set(true);

    component.lastOrderId.set(42);

    component.payWithWebpay();

    expect(ordersMock.createOrder).not.toHaveBeenCalled();

    expect(paymentMock.initiateWebpay).not.toHaveBeenCalled();

    expect(component.cart().length).toBe(1);
  });

  it('debe verificar el pago sin crear otro pedido', () => {

    prepareCustomerCheckout();

    component.paymentPending.set(true);

    component.lastOrderId.set(42);

    ordersMock.getOrders.mockClear();

    component.verifyPendingPayment();

    expect(ordersMock.getOrders).toHaveBeenCalled();

    expect(ordersMock.createOrder).not.toHaveBeenCalled();

    expect(paymentMock.initiateWebpay).not.toHaveBeenCalled();

    expect(component.orderSuccess()).toBe(false);
  });

  function createSessionAccount(
    roles: string[],
    id = 'session-test'
  ): AccountInfo {

    return {
      homeAccountId: `${id}-home`,
      localAccountId: `${id}-local`,
      tenantId: 'test-tenant',
      environment: 'login.microsoftonline.com',
      username: `${id}@example.com`,
      name: 'Usuario de prueba',
      idTokenClaims: {
        roles
      }
    };
  }

  it('debe bloquear cuentas administrativas en la tienda', () => {

    activeAccount = createSessionAccount([
      'Admin',
      'Cliente'
    ]);

    fixture.detectChanges();

    expect(component.errorMessage())
      .toContain('no tiene permisos');

    expect(ordersMock.getProducts)
      .not.toHaveBeenCalled();

    expect(ordersMock.getOrders)
      .not.toHaveBeenCalled();

    expect(paymentMock.initiateWebpay)
      .not.toHaveBeenCalled();
  });

  it('debe bloquear cuentas sin roles autorizados', () => {

    activeAccount = createSessionAccount([]);

    fixture.detectChanges();

    expect(component.errorMessage())
      .toContain('no tiene permisos');

    expect(ordersMock.getProducts)
      .not.toHaveBeenCalled();

    expect(ordersMock.getOrders)
      .not.toHaveBeenCalled();
  });

  it('debe ignorar respuestas de una cuenta anterior', () => {

    activeAccount = createSessionAccount(
      ['Cliente'],
      'cuenta-a'
    );

    const response = new Subject<
      import('../../models/product.model').Product[]
    >();

    ordersMock.getProducts
      .mockReturnValueOnce(response.asObservable());

    fixture.detectChanges();

    expect(ordersMock.getProducts)
      .toHaveBeenCalledTimes(1);

    activeAccount = createSessionAccount(
      ['Cliente'],
      'cuenta-b'
    );

    response.next([{
      id: 1,
      nombre: 'Teclado',
      categoria: 'Tecnologia',
      precio: 15000,
      stock: 5
    }]);

    response.complete();

    expect(component.products()).toEqual([]);

    component.loadProducts();

    expect(ordersMock.getProducts)
      .toHaveBeenCalledTimes(1);

    expect(paymentMock.initiateWebpay)
      .not.toHaveBeenCalled();
  });

  it('debe bloquear nuevas consultas cuando se pierde el rol Cliente', () => {

    activeAccount = createSessionAccount(['Cliente']);

    fixture.detectChanges();

    expect(ordersMock.getProducts)
      .toHaveBeenCalledTimes(1);

    expect(ordersMock.getOrders)
      .toHaveBeenCalledTimes(1);

    activeAccount = createSessionAccount(['Operador']);

    component.loadProducts();

    component.loadOrders();

    component.payWithWebpay();

    expect(ordersMock.getProducts)
      .toHaveBeenCalledTimes(1);

    expect(ordersMock.getOrders)
      .toHaveBeenCalledTimes(1);

    expect(ordersMock.createOrder)
      .not.toHaveBeenCalled();

    expect(paymentMock.initiateWebpay)
      .not.toHaveBeenCalled();
  });
});