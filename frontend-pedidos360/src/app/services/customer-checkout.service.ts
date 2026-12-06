import { Injectable, inject } from '@angular/core';
import type { Signal, WritableSignal } from '@angular/core';
import { firstValueFrom as paymentFirstValue } from 'rxjs';
import { take } from 'rxjs/operators';

import { OrdersService } from './orders.service';
import { PaymentService } from './payment.service';

import { validateCheckoutCart } from '../utils/cart-checkout.util';

import type {
  ExtendedProduct,
  ExtendedCartItem,
  ExtendedOrder
} from '../components/customer-view/customer-view';

export interface CustomerCheckoutContext {

  products: WritableSignal<ExtendedProduct[]>;
  cart: WritableSignal<ExtendedCartItem[]>;

  empresaNombre: WritableSignal<string>;
  loading: WritableSignal<boolean>;
  errorMessage: WritableSignal<string | null>;

  lastOrderId: WritableSignal<number | null>;

  activeSubTab: WritableSignal<'catalog' | 'cart' | 'history'>;

  paymentPending: WritableSignal<boolean>;
  paymentReturnDetected: WritableSignal<boolean>;
  paymentNotice: WritableSignal<string | null>;

  totalAmount: Signal<number>;
  totalItemsCount: Signal<number>;

  readonly cartStorageKey: string;
  readonly pendingOrderStorageKey: string;

  hasActiveSession(): boolean;

  getRealProductImage(product: ExtendedProduct): string;

  getProductDescription(product: ExtendedProduct): string;

  restorePendingPayment(): boolean;

  beginWebpayPayment(): Promise<void>;

  clearVerifiedPurchase(): void;

  saveCart(): void;

  loadOrders(): void;

  startPendingOrderPolling(): void;

  saveOrderDetailToCache(
    orderId: number | undefined,
    cliente: string,
    monto: number,
    detalleProductos: string,
    cantidad: number,
    productoNombre: string
  ): void;
}

@Injectable({
  providedIn: 'root'
})
export class CustomerCheckoutService {

  private readonly ordersService = inject(OrdersService);

  private readonly paymentService = inject(PaymentService);

  restorePendingPayment(context: CustomerCheckoutContext): boolean {

    if (
      typeof window === 'undefined' ||
      !context.hasActiveSession()
    ) {
      return false;
    }

    try {

      const stored = window.sessionStorage.getItem(
        context.pendingOrderStorageKey
      );

      if (stored === null) {
        return false;
      }

      context.paymentPending.set(true);

      const id = Number(stored);

      if (Number.isSafeInteger(id) && id > 0) {

        context.lastOrderId.set(id);

        context.paymentNotice.set(
          `Existe un pedido #${id} pendiente de verificacion. Confirma su estado antes de realizar otra compra.`
        );

      } else {

        context.lastOrderId.set(null);

        context.paymentNotice.set(
          'Existe una solicitud de compra cuyo resultado no se pudo confirmar. Solicita la revision del pedido antes de iniciar otro pago.'
        );

      }

      return true;

    } catch (err) {

      console.error(
        'Error al recuperar pago pendiente:',
        err
      );

      context.paymentPending.set(true);

      context.paymentNotice.set(
        'No fue posible comprobar los pagos pendientes. Solicita una revision antes de volver a comprar.'
      );

      return true;
    }
  }

  checkWebpayReturn(context: CustomerCheckoutContext): void {
    if (typeof window === 'undefined' || !context.hasActiveSession()) return;
    const url = new URL(window.location.href);
    const params = url.searchParams;
    const payment = (params.get('payment') || '')
      .trim()
      .toLowerCase();
    const hasReturn =
      params.has('payment') ||
      params.has('token_ws') ||
      params.has('TBK_TOKEN') ||
      params.has('status');
    if (!hasReturn) return;
    context.paymentReturnDetected.set(true);
    context.activeSubTab.set('history');
    if (
      payment === 'rejected' ||
      payment === 'aborted' ||
      payment === 'error'
    ) {

      context.paymentNotice.set(
        'Webpay informó que el pago no terminó normalmente. Comprobaremos el pedido en el servidor antes de permitir otro intento.'
      );
    } else if (payment === 'pending') {

      context.paymentNotice.set(
        'La transacción requiere verificación. No pagues de nuevo: consultaremos el estado real del pedido.'
      );
    } else {
      context.paymentNotice.set(
        'Regresaste de Webpay. Estamos verificando el pedido en Neon; la URL no confirma por sí sola el pago.'
      );
    }
    [
      'payment',
      'buyOrder',
      'token_ws',
      'TBK_TOKEN',
      'status'
    ].forEach(key => url.searchParams.delete(key));
    window.history.replaceState(
      {},
      document.title,
      url.pathname + url.search + url.hash
    );
  }

  verifyPendingOrder(context: CustomerCheckoutContext, 
    allOrders: ExtendedOrder[]
  ): void {

    if (
      context.loading() ||
      !context.paymentPending()
    ) return;
    const orderId = context.lastOrderId();
    if (orderId == null) return;
    const order = allOrders.find(
      o => Number(o.id) === Number(orderId)
    );
    if (!order) {
      if (context.paymentReturnDetected()) {
        context.paymentNotice.set(
          'No fue posible verificar la orden todavía. Usa «Sincronizar DB»; el carrito permanece guardado.'
        );
      }
      return;
    }
    const status = String(order.estado || '')
      .toUpperCase();
    if (status === 'PAGADO') {
      context.clearVerifiedPurchase();
    } else if (
      ['CANCELADO', 'RECHAZADO', 'ANULADO'].includes(status)
    ) {
      context.paymentPending.set(false);
      context.paymentReturnDetected.set(false);
      if (typeof window !== 'undefined') {

        window.sessionStorage.removeItem(
          context.pendingOrderStorageKey
        );

      }
      context.paymentNotice.set(
        'El servidor informa que el pago no fue aprobado. Se conservó tu carrito y empresa; puedes volver a intentarlo.'
      );
    } else if (context.paymentReturnDetected()) {
      context.paymentNotice.set(
        `La orden #${orderId} figura como «${status}» en la API. Aún no podemos confirmar el pago. Sincroniza el historial después de que el backend procese Webpay.`
      );

    }
  }

  verifyPendingPayment(context: CustomerCheckoutContext): void {

    if (
      !context.hasActiveSession() ||
      context.loading() ||
      !context.paymentPending()
    ) return;

    if (context.lastOrderId() === null) {

      context.paymentNotice.set(
        'No existe un identificador confirmado del pedido. Solicita al administrador revisar la compra registrada antes de volver a pagar.'
      );

      return;
    }

    context.paymentNotice.set(
      `Consultando el estado del pedido #${context.lastOrderId()}...`
    );

    context.loadOrders();
    context.startPendingOrderPolling();
  }

  payWithWebpay(context: CustomerCheckoutContext): void {
    if (!context.hasActiveSession() || context.loading() ||
        context.paymentPending() || !context.cart().length) return;

    context.loading.set(true);
    context.errorMessage.set(null);

    // Consultar el catálogo real antes de crear la orden.
    this.ordersService.getProducts().pipe(take(1)).subscribe({
      next: data => {
        if (!context.hasActiveSession()) {
          context.loading.set(false);
          return;
        }
        if (!Array.isArray(data)) {
          context.loading.set(false);
          context.errorMessage.set('No se pudo verificar el catálogo. No se inició el pago.');
          return;
        }

        const catalog: ExtendedProduct[] = data.map(p => ({
          ...p,
          imagenUrl: context.getRealProductImage(p),
          descripcion: context.getProductDescription(p)
        }));
        context.products.set(catalog);
        const {
          updated,
          issues,
          priceChanged,
          total
        } = validateCheckoutCart(
          context.cart(),
          catalog
        );

        context.cart.set(updated);
        context.saveCart();
        context.loading.set(false);

        if (issues.length) {
          context.errorMessage.set(issues.join(' '));
          return;
        }
        if (!Number.isSafeInteger(total) || total <= 0) {
          context.errorMessage.set('El monto total no es válido para Webpay.');
          return;
        }
        if (priceChanged) {
          context.errorMessage.set('El precio de uno o más productos cambió. Revisa el nuevo total y confirma el pago nuevamente.');
          return;
        }

        void context.beginWebpayPayment();
      },
      error: () => {
        context.loading.set(false);
        if (context.hasActiveSession()) {
          context.errorMessage.set('No se pudo comprobar el catálogo actualizado. Intenta nuevamente; no se inició el pago.');
        }
      }
    });
  }

  async beginWebpayPayment(context: CustomerCheckoutContext): Promise<void> {

    if (
      !context.hasActiveSession() ||
      context.loading() ||
      context.paymentPending() ||
      !context.cart().length
    ) return;

    if (typeof window === 'undefined') return;

    try {

      if (
        window.sessionStorage.getItem(
          'pedidos360_orden_webpay_pendiente'
        )
      ) {

        context.errorMessage.set(
          'Existe un pago pendiente de la version anterior. Solicita su verificacion antes de volver a pagar.'
        );

        return;
      }

    } catch {

      context.errorMessage.set(
        'No fue posible comprobar el almacenamiento de la sesion. No se inicio el pago.'
      );

      return;
    }

    if (context.restorePendingPayment()) return;

    const clienteClean = context.empresaNombre().trim();

    if (!clienteClean) {

      context.errorMessage.set(
        'Debes seleccionar una empresa antes de realizar el pago.'
      );

      return;
    }

    const montoTotal = context.totalAmount();
    const cantidadTotal = context.totalItemsCount();

    if (
      !Number.isSafeInteger(montoTotal) ||
      montoTotal <= 0 ||
      !Number.isSafeInteger(cantidadTotal) ||
      cantidadTotal <= 0
    ) {

      context.errorMessage.set(
        'El monto o cantidad del pedido no es valido.'
      );

      return;
    }

    const items = context.cart().map(item => ({
      productId: item.product.id,
      nombre: item.product.nombre,
      quantity: item.quantity,
      price: item.product.precio
    }));

    const firstItem = context.cart()[0];

    const detalleString = JSON.stringify(items);

    const orderPayload: ExtendedOrder = {
      cliente: clienteClean,
      monto: montoTotal,
      estado: 'CREADO',
      fecha: new Date().toISOString().split('T')[0],
      productoId: firstItem.product.id,
      productoNombre: firstItem.product.nombre,
      cantidad: cantidadTotal,
      metodoPago: 'Webpay Transbank',
      detalleProductos: detalleString
    };

    const pendingKey = context.pendingOrderStorageKey;

    context.loading.set(true);
    context.errorMessage.set(null);
    context.paymentNotice.set(null);
    context.lastOrderId.set(null);

    // Guardar una marca antes de enviar el POST.
    // Si se pierde la respuesta, no se crea otro pedido automaticamente.

    try {

      window.sessionStorage.setItem(
        context.cartStorageKey,
        JSON.stringify(context.cart())
      );

      window.sessionStorage.setItem(
        pendingKey,
        'CREACION_NO_CONFIRMADA'
      );

    } catch (err) {

      context.loading.set(false);

      console.error(
        'Error al proteger el pedido:',
        err
      );

      context.errorMessage.set(
        'No fue posible proteger el carrito. No se envio el pedido al servidor.'
      );

      return;
    }

    context.paymentPending.set(true);

    let orderId: number | null = null;
    let redirectStarted = false;

    try {

      const createdOrder = await paymentFirstValue(
        this.ordersService.createOrder(orderPayload)
      );

      const receivedId = Number(createdOrder?.id);

      if (
        !Number.isSafeInteger(receivedId) ||
        receivedId <= 0
      ) {

        throw new Error(
          'La API no devolvio un identificador valido.'
        );

      }

      orderId = receivedId;

      if (context.hasActiveSession()) {
        context.lastOrderId.set(orderId);
      }

      // Guardar el ID inmediatamente despues de crear el pedido,
      // antes de solicitar una transaccion a Webpay.

      window.sessionStorage.setItem(
        pendingKey,
        String(orderId)
      );

      if (!context.hasActiveSession()) return;

      context.saveOrderDetailToCache(
        orderId,
        clienteClean,
        montoTotal,
        detalleString,
        cantidadTotal,
        firstItem.product.nombre
      );

      context.paymentNotice.set(
        `Pedido #${orderId} registrado. Iniciando Webpay.`
      );

      const paymentPayload = {
        orderId,
        amount: montoTotal,
        totalAmount: montoTotal,
        items: items.map(item => ({
          productId: item.productId,
          quantity: item.quantity,
          price: item.price
        }))
      };

      const res: any = await paymentFirstValue(
        this.paymentService.initiateWebpay(
          paymentPayload
        )
      );

      if (!context.hasActiveSession()) return;

      const webpayUrl = res?.url || res?.urlWebpay;
      const webpayToken = res?.token || res?.token_ws;

      if (!webpayUrl || !webpayToken) {

        throw new Error(
          'Webpay no devolvio una URL y token validos.'
        );

      }

      this.paymentService.redirectToWebpay(
        webpayUrl,
        webpayToken
      );

      redirectStarted = true;

    } catch (err) {

      console.error(
        'Error durante el proceso de compra:',
        err
      );

      if (context.hasActiveSession()) {

        context.paymentPending.set(true);

        if (orderId !== null) {

          context.errorMessage.set(
            `El pedido #${orderId} fue registrado, pero el pago no pudo confirmarse. Verifica su estado antes de volver a comprar.`
          );

        } else {

          context.errorMessage.set(
            'No se pudo confirmar si el pedido fue registrado. El carrito se conserva y se requiere verificar el resultado antes de iniciar otra compra.'
          );

        }

        context.paymentNotice.set(
          context.errorMessage()
        );

      }

    } finally {

      context.loading.set(false);

      if (
        !redirectStarted &&
        context.hasActiveSession() &&
        context.paymentPending() &&
        context.lastOrderId() !== null
      ) {

        context.startPendingOrderPolling();

      }

    }
  }
}
