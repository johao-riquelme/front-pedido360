import { TestBed } from '@angular/core/testing';

import { provideHttpClient } from '@angular/common/http';

import {
  HttpTestingController,
  provideHttpClientTesting
} from '@angular/common/http/testing';

import {
  beforeEach,
  afterEach,
  describe,
  expect,
  it,
  vi
} from 'vitest';

import { OrdersService } from './orders.service';
import { PaymentService } from './payment.service';

import type { Order } from '../models/order.model';
import type { Product } from '../models/product.model';

describe('Pedidos360 API Services', () => {

  let ordersService: OrdersService;
  let paymentService: PaymentService;
  let httpMock: HttpTestingController;

  const order: Order = {
    id: 1,
    cliente: 'Empresa de prueba',
    monto: 20000,
    estado: 'CREADO',
    productoId: 1,
    productoNombre: 'Teclado',
    cantidad: 2
  };

  const product: Product = {
    id: 1,
    nombre: 'Teclado',
    categoria: 'Tecnologia',
    precio: 10000,
    stock: 20
  };

  beforeEach(() => {

    TestBed.configureTestingModule({
      providers: [
        provideHttpClient(),
        provideHttpClientTesting()
      ]
    });

    ordersService = TestBed.inject(OrdersService);

    paymentService = TestBed.inject(PaymentService);

    httpMock = TestBed.inject(HttpTestingController);
  });

  afterEach(() => {
    httpMock.verify();
    vi.restoreAllMocks();
  });

  it('debe consultar pedidos y normalizar sus montos', () => {

    ordersService.getOrders().subscribe(result => {

      expect(result.length).toBe(2);

      expect(result[0].monto).toBe(20000);

      expect(result[1].monto).toBe(35000);
    });

    const req = httpMock.expectOne('/api/orders');

    expect(req.request.method).toBe('GET');

    req.flush([
      order,
      {
        id: 2,
        cliente: 'Otra empresa',
        total: 35000,
        estado: 'PAGADO'
      }
    ]);
  });

  it('debe enviar correctamente los datos al crear un pedido', () => {

    ordersService.createOrder(order).subscribe(result => {

      expect(result.id).toBe(1);

      expect(result.estado).toBe('CREADO');
    });

    const req = httpMock.expectOne('/api/orders');

    expect(req.request.method).toBe('POST');

    expect(req.request.body).toEqual({
      ...order,
      total: 20000
    });

    req.flush(order);
  });

  it('debe actualizar pedidos sin sobrescribir montos innecesariamente', () => {

    ordersService.updateOrder(1, {
      cliente: 'Empresa actualizada'
    }).subscribe();

    const req = httpMock.expectOne('/api/orders/1');

    expect(req.request.method).toBe('PUT');

    expect(req.request.body).toEqual({
      cliente: 'Empresa actualizada'
    });

    expect(req.request.body.total).toBeUndefined();

    req.flush({
      ...order,
      cliente: 'Empresa actualizada'
    });

    ordersService.updateOrder(1, {
      monto: 30000
    }).subscribe();

    const amountRequest = httpMock.expectOne('/api/orders/1');

    expect(amountRequest.request.method).toBe('PUT');

    expect(amountRequest.request.body).toEqual({
      monto: 30000,
      total: 30000
    });

    amountRequest.flush({
      ...order,
      monto: 30000
    });
  });

  it('debe actualizar estados y eliminar pedidos', () => {

    ordersService.updateStatus(
      1,
      'ACEPTADO'
    ).subscribe();

    const statusRequest = httpMock.expectOne(
      '/api/orders/1/status'
    );

    expect(statusRequest.request.method).toBe('PUT');

    expect(statusRequest.request.body).toEqual({
      estado: 'ACEPTADO'
    });

    statusRequest.flush({
      ...order,
      estado: 'ACEPTADO'
    });

    ordersService.deleteOrder(1).subscribe();

    const deleteRequest = httpMock.expectOne(
      '/api/orders/1'
    );

    expect(deleteRequest.request.method).toBe('DELETE');

    deleteRequest.flush(null);
  });

  it('debe utilizar correctamente los endpoints de productos', () => {

    ordersService.getProducts().subscribe(result => {

      expect(result).toEqual([product]);
    });

    const getRequest = httpMock.expectOne('/api/products');

    expect(getRequest.request.method).toBe('GET');

    getRequest.flush([product]);

    ordersService.createProduct(product).subscribe();

    const createRequest = httpMock.expectOne(
      '/api/products'
    );

    expect(createRequest.request.method).toBe('POST');

    expect(createRequest.request.body).toEqual(product);

    createRequest.flush(product);

    ordersService.updateProduct(1, {
      stock: 18
    }).subscribe();

    const updateRequest = httpMock.expectOne(
      '/api/products/1'
    );

    expect(updateRequest.request.method).toBe('PUT');

    expect(updateRequest.request.body).toEqual({
      stock: 18
    });

    updateRequest.flush({
      ...product,
      stock: 18
    });

    ordersService.deleteProduct(1).subscribe();

    const deleteRequest = httpMock.expectOne(
      '/api/products/1'
    );

    expect(deleteRequest.request.method).toBe('DELETE');

    deleteRequest.flush(null);
  });

  it('debe enviar correctamente una solicitud de pago Webpay', () => {

    const payload = {
      orderId: 1,
      amount: 20000,
      totalAmount: 20000,
      items: [{
        productId: 1,
        quantity: 2,
        price: 10000
      }]
    };

    const response = {
      url: 'https://webpay3gint.transbank.cl/webpayserver/initTransaction',
      token: 'a'.repeat(64)
    };

    paymentService.initiateWebpay(payload).subscribe(result => {

      expect(result).toEqual(response);
    });

    const req = httpMock.expectOne(
      '/api/payments/initiate'
    );

    expect(req.request.method).toBe('POST');

    expect(req.request.body).toEqual(payload);

    req.flush(response);
  });

  it('debe rechazar URLs y tokens Webpay invalidos', () => {

    const token = 'a'.repeat(64);

    const validUrl =
      'https://webpay3gint.transbank.cl/webpayserver/initTransaction';

    const submitSpy = vi.spyOn(
      HTMLFormElement.prototype,
      'submit'
    ).mockImplementation(() => undefined);

    const invalidUrls = [
      'http://webpay3gint.transbank.cl/webpayserver/initTransaction',
      'https://example.com/webpayserver/initTransaction',
      'https://webpay3gint.transbank.cl/ruta-incorrecta',
      'https://webpay3gint.transbank.cl.example.com/webpayserver/initTransaction',
      validUrl + '?redirect=incorrecto'
    ];

    for (const url of invalidUrls) {

      expect(() =>
        paymentService.redirectToWebpay(url, token)
      ).toThrow();
    }

    expect(() =>
      paymentService.redirectToWebpay(validUrl, 'token-invalido')
    ).toThrow();

    expect(() =>
      paymentService.redirectToWebpay(
        validUrl,
        ' '.repeat(64)
      )
    ).toThrow();

    expect(submitSpy).not.toHaveBeenCalled();
  });

  it('debe preparar correctamente el formulario de redireccion Webpay', () => {

    const url =
      'https://webpay3gint.transbank.cl/webpayserver/initTransaction';

    const token = 'b'.repeat(64);

    let submittedForm: HTMLFormElement | null = null;

    const submitSpy = vi.spyOn(
      HTMLFormElement.prototype,
      'submit'
    ).mockImplementation(function (
      this: HTMLFormElement
    ) {

      submittedForm = this;

      expect(this.method.toUpperCase()).toBe('POST');

      expect(this.action).toBe(url);

      expect(this.target).toBe('_self');

      const input = this.querySelector<HTMLInputElement>(
        'input[name="token_ws"]'
      );

      expect(input?.type).toBe('hidden');

      expect(input?.value).toBe(token);

      expect(document.body.contains(this)).toBe(true);
    });

    paymentService.redirectToWebpay(url, token);

    expect(submitSpy).toHaveBeenCalledTimes(1);

    expect(submittedForm).not.toBeNull();

    expect(
      document.body.contains(submittedForm)
    ).toBe(false);
  });

});
