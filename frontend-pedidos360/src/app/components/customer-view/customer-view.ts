import { CustomerCheckoutService, type CustomerCheckoutContext } from '../../services/customer-checkout.service';
import { calculateCartTotal, countCartItems } from '../../utils/cart-checkout.util';

import {
  productImage,
  productDescription,
  listProductCategories,
  filterCatalogProducts
} from '../../utils/product-view.util';


import { Component, OnInit, OnDestroy, inject, signal, computed } from '@angular/core';
import { interval, Subscription } from 'rxjs';
import { take } from 'rxjs/operators';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { Product } from '../../models/product.model';
import { Order } from '../../models/order.model';
import { orderSummary } from '../../utils/order-items.util';
import { OrdersService } from '../../services/orders.service';

import { ToastService } from '../../services/toast.service';
import { MsalService } from '@azure/msal-angular';
import { AccountInfo } from '@azure/msal-browser';

export interface ExtendedProduct extends Product {
  imagenUrl?: string;
  descripcion?: string;
}
export interface ExtendedCartItem {
  product: ExtendedProduct;
  quantity: number;
}
export interface ExtendedOrder extends Order {
  productoId?: number;
  productoNombre?: string;
  cantidad?: number;
  metodoPago?: string;
  detalleProductos?: string;
}
@Component({
  selector: 'app-customer-view',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './customer-view.html',
  styleUrls: [
    './customer-view.css',
    './customer-view-checkout.css'
  ]
})
export class CustomerViewComponent implements OnInit, OnDestroy {

  private ordersService = inject(OrdersService);
  private readonly checkoutService = inject(CustomerCheckoutService);

  private readonly msal = inject(MsalService);

  readonly toastService = inject(ToastService);

  // Las claves se inicializan con la identidad de la cuenta activa de MSAL.
  // No se reutilizan datos antiguos que no tienen un propietario identificado.
  private accountNamespace = '';

  private accountKey(account: AccountInfo): string {
    return encodeURIComponent(JSON.stringify([
      account.tenantId,
      account.homeAccountId,
      account.localAccountId
    ]));
  }

  private isCustomerAccount(account: AccountInfo | null): boolean {

    if (!account) return false;

    const roles = account.idTokenClaims?.roles;

    return Array.isArray(roles) &&
      roles.includes('Cliente') &&
      !roles.includes('Admin') &&
      !roles.includes('Operador');
  }

  private hasActiveSession(): boolean {
    const account = this.msal.instance.getActiveAccount();

    return !!account &&
      !!this.accountNamespace &&
      this.isCustomerAccount(account) &&
      this.accountKey(account) === this.accountNamespace;
  }

  private get empresaStorageKey(): string {
    return `pedidos360_empresa_activa:${this.accountNamespace}`;
  }
  private get cartStorageKey(): string {
    return `pedidos360_carrito_en_proceso:${this.accountNamespace}`;
  }
  private get pendingOrderStorageKey(): string {
    return `pedidos360_orden_webpay_pendiente:${this.accountNamespace}`;
  }
  private get orderDetailsCacheKey(): string {
    return `pedidos360_detalle_ordenes:${this.accountNamespace}`;
  }

  private pendingCheckSubscription?: Subscription;

  products = signal<ExtendedProduct[]>([]);
  orders = signal<ExtendedOrder[]>([]);
  empresaNombre = signal<string>('');
  cart = signal<ExtendedCartItem[]>([]);
  loading = signal<boolean>(false);
  errorMessage = signal<string | null>(null);
  orderSuccess = signal<boolean>(false);
  lastOrderId = signal<number | null>(null);

  activeSubTab = signal<'catalog' | 'cart' | 'history'>('catalog');

  searchQuery = signal<string>('');
  selectedCategory = signal<string>('');

  showCompanyModal = signal(false);
  companyDraft = signal('');
  companyModalError = signal('');
  pendingProduct = signal<ExtendedProduct | null>(null);

  paymentPending = signal(false);
  paymentReturnDetected = signal(false);
  paymentNotice = signal<string | null>(null);

  getRealProductImage(product: Partial<Product> | null | undefined): string {
    return productImage(product, 'customer');
  }
  getProductDescription(product: Partial<Product> | null | undefined): string {
    return productDescription(product);
  }
  categories = computed(() =>
    listProductCategories(this.products())
  );

  filteredProducts = computed(() =>
    filterCatalogProducts(
      this.products(),
      this.searchQuery(),
      this.selectedCategory()
    )
  );

  myCompanyOrders = computed(() => {

    const empresa = this.empresaNombre()
      .toLocaleLowerCase('es')
      .trim();

    if (!empresa) return [];

    return this.orders().filter(order =>
      (order.cliente || '')
        .toLocaleLowerCase('es')
        .trim() === empresa
    );
  });

  totalAmount = computed(() =>
    calculateCartTotal(this.cart())
  );

  totalItemsCount = computed(() =>
    countCartItems(this.cart())
  );

  ngOnInit(): void {
    const account = this.msal.instance.getActiveAccount();
    if (!account || !account.homeAccountId || !account.tenantId || !account.localAccountId) {
      this.errorMessage.set('No existe una sesión activa. Inicia sesión nuevamente.');
      return;
    }

    if (!this.isCustomerAccount(account)) {

      this.errorMessage.set(
        'La cuenta activa no tiene permisos para acceder a la tienda.'
      );

      return;
    }

    this.accountNamespace = this.accountKey(account);
    this.restoreBrowserState();
    this.loadProducts();
    this.checkWebpayReturn();
    this.loadOrders();

    if (this.paymentPending()) {
      this.startPendingOrderPolling();
    }

  }


  ngOnDestroy(): void {

    // Invalidar las respuestas pendientes de esta instancia.
    this.accountNamespace = '';

    this.pendingCheckSubscription?.unsubscribe();
    this.pendingCheckSubscription = undefined;

    this.toastService.cerrar();
  }

  private readOrderDetailsCache(): Record<
    string,
    {
      detalleProductos: string;
      cantidad: number;
      productoNombre: string;
    }
  > {

    if (typeof window === 'undefined' || !this.hasActiveSession()) return {};
    try {

      const raw = window.localStorage.getItem(
        this.orderDetailsCacheKey
      );
      return raw ? JSON.parse(raw) : {};

    } catch {
      return {};

    }

  }
  private saveOrderDetailToCache(
    orderId: number | undefined,
    cliente: string,
    monto: number,
    detalleProductos: string,
    cantidad: number,
    productoNombre: string
  ): void {
    if (typeof window === 'undefined' || !this.hasActiveSession()) return;
    try {

      const cache = this.readOrderDetailsCache();
      const entry = {
        detalleProductos,
        cantidad,
        productoNombre
      };

      if (orderId != null) {
        cache[`id:${orderId}`] = entry;
      }
      cache[
        `sig:${cliente.toLowerCase().trim()}:${monto}`
      ] = entry;
      window.localStorage.setItem(
        this.orderDetailsCacheKey,
        JSON.stringify(cache)
      );
    } catch (err) {
      console.warn(
        'No fue posible guardar caché de detalle de orden:',
        err
      );

    }

  }
  private startPendingOrderPolling(): void {

    if (
      !this.hasActiveSession() ||
      this.pendingCheckSubscription ||
      !this.paymentPending() ||
      this.lastOrderId() === null
    ) return;

    this.pendingCheckSubscription = interval(2500)
      .pipe(take(8))
      .subscribe({

        next: () => {

          if (!this.hasActiveSession()) {
            this.pendingCheckSubscription?.unsubscribe();
            this.pendingCheckSubscription = undefined;
            return;
          }

          if (this.paymentPending()) {
            this.loadOrders();
          } else {
            this.pendingCheckSubscription?.unsubscribe();
            this.pendingCheckSubscription = undefined;
          }
        },
        complete: () => {
          this.pendingCheckSubscription = undefined;

          if (!this.hasActiveSession()) return;

          if (this.paymentPending()) {
            this.paymentNotice.set(
              'El pedido aún no figura como PAGADO. Tu carrito está protegido. Puedes usar «Sincronizar DB» para volver a consultar el servidor.'
            );
          }
        }
      });
  }

  private get checkoutContext(): CustomerCheckoutContext {

    const view = this;

    return {
      products: this.products,
      cart: this.cart,
      empresaNombre: this.empresaNombre,
      loading: this.loading,
      errorMessage: this.errorMessage,
      lastOrderId: this.lastOrderId,
      activeSubTab: this.activeSubTab,
      paymentPending: this.paymentPending,
      paymentReturnDetected: this.paymentReturnDetected,
      paymentNotice: this.paymentNotice,
      totalAmount: this.totalAmount,
      totalItemsCount: this.totalItemsCount,

      get cartStorageKey() {
        return view.cartStorageKey;
      },

      get pendingOrderStorageKey() {
        return view.pendingOrderStorageKey;
      },

      hasActiveSession: () => this.hasActiveSession(),
      getRealProductImage: product => this.getRealProductImage(product),
      getProductDescription: product => this.getProductDescription(product),
      restorePendingPayment: () => this.restorePendingPayment(),
      beginWebpayPayment: () => this.beginWebpayPayment(),
      clearVerifiedPurchase: () => this.clearVerifiedPurchase(),
      saveCart: () => this.saveCart(),
      loadOrders: () => this.loadOrders(),
      startPendingOrderPolling: () => this.startPendingOrderPolling(),
      saveOrderDetailToCache: (...args) => this.saveOrderDetailToCache(...args)
    };
  }

  private restorePendingPayment(): boolean {
    return this.checkoutService.restorePendingPayment(this.checkoutContext);
  }

  private restoreBrowserState(): void {

    if (
      typeof window === 'undefined' ||
      !this.hasActiveSession()
    ) return;

    this.restorePendingPayment();

    try {
      this.empresaNombre.set(
        window.localStorage.getItem(
          this.empresaStorageKey
        ) || ''
      );
      const storedCart = window.sessionStorage.getItem(
        this.cartStorageKey
      );
      if (storedCart) {
        const parsed: unknown = JSON.parse(storedCart);
        if (Array.isArray(parsed)) {
          this.cart.set(
            parsed.filter((item: any) =>
              item &&
              item.product &&
              typeof item.product.id === 'number' &&
              typeof item.quantity === 'number' &&
              item.quantity > 0
            )
          );
        }
      }


    } catch (err) {

      console.warn(
        'No fue posible restaurar el carrito:',
        err
      );
    }
  }

  private saveCart(): void {
    if (typeof window === 'undefined' || !this.hasActiveSession()) return;
    try {
      window.sessionStorage.setItem(
        this.cartStorageKey,
        JSON.stringify(this.cart())
      );

    } catch (err) {
      console.warn(
        'No fue posible guardar el carrito:',
        err
      );
    }
  }

  private clearVerifiedPurchase(): void {
    this.pendingCheckSubscription?.unsubscribe();
    this.pendingCheckSubscription = undefined;
    this.cart.set([]);
    this.saveCart();
    this.paymentPending.set(false);
    this.paymentReturnDetected.set(false);
    this.paymentNotice.set(null);
    this.orderSuccess.set(true);
    this.activeSubTab.set('history');
    if (typeof window !== 'undefined') {
      window.sessionStorage.removeItem(
        this.pendingOrderStorageKey
      );
    }
    this.loadProducts();
  }
  checkWebpayReturn(): void {
    this.checkoutService.checkWebpayReturn(this.checkoutContext);
  }
  loadProducts(): void {
    if (!this.hasActiveSession()) return;
    this.ordersService.getProducts().subscribe({
      next: data => {
        if (!this.hasActiveSession()) return;
        if (!Array.isArray(data)) {
          this.products.set([]);
          return;
        }
        const mapped = data.map((p: any) => ({
          ...p,
          imagenUrl: this.getRealProductImage(p),
          descripcion: this.getProductDescription(p)
        }));
        this.products.set(mapped);
      },
      error: err => {
        if (!this.hasActiveSession()) return;

        console.error('Error productos:', err);
        if (this.products().length === 0) {
          this.errorMessage.set(
            'Error al conectar con el catálogo en Neon DB.'
          );
        }
      }
    });
  }
  getOrderSummaryLabel(order: ExtendedOrder): string {
    return orderSummary(order, this.products());
  }

  loadOrders(): void {
    if (!this.hasActiveSession()) return;
    this.ordersService.getOrders().subscribe({
      next: data => {
        if (!this.hasActiveSession()) return;
        if (!Array.isArray(data)) {
          if (this.orders().length === 0) {
            this.orders.set([]);
          }
          return;
        }
        const formatted: ExtendedOrder[] = data.map(o => ({
          ...o,
          cliente: o.cliente || 'Empresa No Especificada',
          monto: o.monto ?? o.total ?? 0
        }));
        this.errorMessage.set(null);
        this.orders.set(formatted);
        this.verifyPendingOrder(formatted);
      },
      error: err => {
        if (!this.hasActiveSession()) return;

        console.error('Error pedidos:', err);
        if (this.orders().length === 0) {
          this.errorMessage.set(
            'Error al cargar pedidos desde Neon DB.'
          );
        }
      }
    });
  }
  private verifyPendingOrder(
    allOrders: ExtendedOrder[]
  ): void {
    this.checkoutService.verifyPendingOrder(this.checkoutContext, allOrders);
  }

  setSubTab(
    tab: 'catalog' | 'cart' | 'history'
  ): void {
    this.activeSubTab.set(tab);
    if (tab === 'history') {
      this.loadOrders();
    }
  }

  addToCart(product: ExtendedProduct): void {
    if (!this.hasActiveSession()) return;

    if (
      this.loading() ||
      this.paymentPending()
    ) {
      this.errorMessage.set(
        'Hay un pago pendiente de verificación. No modifiques el carrito hasta confirmar su estado.'
      );
      this.toastService.mostrar({
        titulo: 'Carrito bloqueado',
        mensaje: 'Espera la confirmación del pago antes de modificar el carrito.',
        tipo: 'warning',
        duracion: 4500
      });
      return;
    }
    if (product.stock <= 0) {
      this.toastService.mostrar({
        titulo: 'Producto agotado',
        mensaje: `${product.nombre} no tiene unidades disponibles.`,
        tipo: 'warning',
        duracion: 4500
      });
      return;
    }
    if (!this.empresaNombre().trim()) {
      this.pendingProduct.set(product);
      this.companyDraft.set('');
      this.companyModalError.set('');
      this.showCompanyModal.set(true);
      return;
    }
    this.addProductInternal(product);
  }
  private addProductInternal(
    product: ExtendedProduct
  ): void {
    this.errorMessage.set(null);
    const existing = this.cart().find(
      item => item.product.id === product.id
    );
    if (existing) {
      if (existing.quantity >= product.stock) {
        this.errorMessage.set(
          `Stock máximo alcanzado (${product.stock} un.) para ${product.nombre}.`
        );
        this.toastService.mostrar({
          titulo: 'Stock insuficiente',
          mensaje: `Solo hay ${product.stock} unidades disponibles de ${product.nombre}.`,
          tipo: 'warning',
          duracion: 4500
        });
        return;
      }
      this.cart.update(items =>
        items.map(item =>
          item.product.id === product.id
            ? {
                ...item,
                quantity: item.quantity + 1
              }
            : item
        )
      );
    } else {

      this.cart.update(items => [
        ...items,
        {
          product,
          quantity: 1
        }
      ]);
    }
    this.saveCart();
    this.toastService.mostrar({
      titulo: '¡Producto añadido al carrito!',
      mensaje: `${product.nombre} se agregó correctamente.`,
      tipo: 'success',
      duracion: 3000
    });
  }
  requestCompanyChange(): void {
    if (!this.hasActiveSession()) return;

    if (
      this.cart().length > 0 ||
      this.loading() ||
      this.paymentPending()
    ) {
      this.errorMessage.set(
        'Para cambiar de empresa, primero debes dejar el carrito vacío y no tener pagos pendientes.'
      );
      return;
    }
    this.pendingProduct.set(null);
    this.companyDraft.set(this.empresaNombre());
    this.companyModalError.set('');
    this.showCompanyModal.set(true);
  }

  confirmCompany(): void {
    if (!this.hasActiveSession()) return;

    const company = this.companyDraft()
      .trim()
      .replace(/\s+/g, ' ');

    if (
      company.length < 2 ||
      company.length > 120
    ) {
      this.companyModalError.set(
        'Ingresa una razón social válida (entre 2 y 120 caracteres).'
      );
      return;
    }
    if (
      this.cart().length > 0 ||
      this.paymentPending()
    ) {
      this.companyModalError.set(
        'No es posible cambiar la empresa con productos o pagos pendientes.'
      );
      return;
    }

    this.empresaNombre.set(company);
    if (typeof window !== 'undefined') {
      try {
        window.localStorage.setItem(this.empresaStorageKey, company);
      } catch (err) {
        console.warn('No fue posible guardar la empresa:', err);
      }
    }
    const product = this.pendingProduct();
    this.cancelCompanyModal();
    this.errorMessage.set(null);
    if (product) {
      this.addProductInternal(product);
    }

  }
  cancelCompanyModal(): void {
    this.showCompanyModal.set(false);
    this.companyDraft.set('');
    this.companyModalError.set('');
    this.pendingProduct.set(null);
  }
  updateQuantity(
    productId: number | undefined,
    delta: number
  ): void {
    if (!this.hasActiveSession()) return;

    if (
      productId == null ||
      this.loading() ||
      this.paymentPending()
    ) return;

    const item = this.cart().find(
      i => i.product.id === productId
    );

    if (!item) return;
    const qty = item.quantity + delta;

    if (delta > 0 && qty > item.product.stock) {
      this.errorMessage.set(
        `No puedes superar las ${item.product.stock} unidades disponibles.`
      );

      this.toastService.mostrar({
        titulo: 'Stock insuficiente',
        mensaje: `Solo hay ${item.product.stock} unidades disponibles de ${item.product.nombre}.`,
        tipo: 'warning',
        duracion: 4500

      });
      return;
    }

    this.errorMessage.set(null);
    this.cart.update(items =>
      qty <= 0
        ? items.filter(
            i => i.product.id !== productId
          )
        : items.map(i =>
            i.product.id === productId
              ? {
                  ...i,
                  quantity: qty
                }
              : i
          )
    );

    this.saveCart();

    if (qty <= 0) {

      this.toastService.mostrar({
        titulo: 'Producto eliminado',
        mensaje: `${item.product.nombre} se retiró del carrito.`,
        tipo: 'info',
        duracion: 3000
      });
    } else {
      this.toastService.mostrar({

        titulo: 'Cantidad actualizada',
        mensaje: `${item.product.nombre}: ${qty} unidades en el carrito.`,
        tipo: 'success',
        duracion: 3000
      });
    }
  }
  removeFromCart(productId?: number): void {
    if (!this.hasActiveSession()) return;

    if (
      productId == null ||
      this.loading() ||
      this.paymentPending()
    ) return;
    const item = this.cart().find(
      i => i.product.id === productId
    );
    if (!item) return;
    this.cart.update(items =>
      items.filter(
        item => item.product.id !== productId
      )
    );
    this.saveCart();
    this.errorMessage.set(null);

    this.toastService.mostrar({
      titulo: 'Producto eliminado',
      mensaje: `${item.product.nombre} se retiró del carrito.`,
      tipo: 'info',
      duracion: 3000
    });

  }

  verifyPendingPayment(): void {
    this.checkoutService.verifyPendingPayment(this.checkoutContext);
  }

  payWithWebpay(): void {
    this.checkoutService.payWithWebpay(this.checkoutContext);
  }

  private async beginWebpayPayment(): Promise<void> {
    return this.checkoutService.beginWebpayPayment(this.checkoutContext);
  }
  closeSuccessModal(): void {
    this.orderSuccess.set(false);
    this.setSubTab('history');
  }
}