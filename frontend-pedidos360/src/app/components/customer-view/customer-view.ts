import { Component, OnInit, OnDestroy, inject, signal, computed } from '@angular/core';
import { interval, Subscription } from 'rxjs';
import { take } from 'rxjs/operators';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { Product } from '../../models/product.model';
import { Order } from '../../models/order.model';
import { orderSummary } from '../../utils/order-items.util';
import { OrdersService } from '../../services/orders.service';
import { PaymentService } from '../../services/payment.service';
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
  styleUrl: './customer-view.css'
})
export class CustomerViewComponent implements OnInit, OnDestroy {

  private ordersService = inject(OrdersService);
  private paymentService = inject(PaymentService);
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

  private hasActiveSession(): boolean {
    const account = this.msal.instance.getActiveAccount();
    return !!account && !!this.accountNamespace &&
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

  getRealProductImage(product: any): string {

    if (
      product?.imagenUrl &&
      product.imagenUrl.startsWith('http') &&
      !product.imagenUrl.includes('picsum')
    ) {
      return product.imagenUrl;
    }

    const name = (product?.nombre || '').toLowerCase();

    if (
      name.includes('mouse') ||
      name.includes('ratón') ||
      name.includes('raton')
    ) {
      return 'https://images.unsplash.com/photo-1615663245857-ac93bb7c39e7?w=800&auto=format&fit=crop&q=80';
    }

    if (
      name.includes('teclado') ||
      name.includes('keyboard')
    ) {
      return 'https://images.unsplash.com/photo-1587829741301-dc798b83add3?w=800&auto=format&fit=crop&q=80';
    }

    if (
      name.includes('laptop') ||
      name.includes('notebook') ||
      name.includes('macbook') ||
      name.includes('computador')
    ) {
      return 'https://images.unsplash.com/photo-1517336714731-489689fd1ca8?w=800&auto=format&fit=crop&q=80';
    }

    if (
      name.includes('monitor') ||
      name.includes('pantalla')
    ) {
      return 'https://images.unsplash.com/photo-1527443224154-c4a3942d3acf?w=800&auto=format&fit=crop&q=80';
    }

    if (
      name.includes('audifono') ||
      name.includes('headphone') ||
      name.includes('auricular')
    ) {
      return 'https://images.unsplash.com/photo-1505740420928-5e560c06d30e?w=800&auto=format&fit=crop&q=80';
    }

    if (
      name.includes('silla') ||
      name.includes('chair')
    ) {
      return 'https://images.unsplash.com/photo-1580481072645-022f9a6d1270?w=800&auto=format&fit=crop&q=80';
    }

    return 'https://images.unsplash.com/photo-1526738549149-8e07eca6c147?w=800&auto=format&fit=crop&q=80';
  }
  getProductDescription(product: any): string {
    if (product?.descripcion) {
      return product.descripcion;
    }
    const name = (product?.nombre || '').toLowerCase();
    if (name.includes('mouse')) {
      return 'Sensor óptico de alta precisión, diseño ergonómico y conexión inalámbrica 2.4GHz de baja latencia.';
    }
    if (name.includes('teclado')) {
      return 'Switches mecánicos de alta durabilidad, retroiluminación y estructura reforzada para uso intensivo.';
    }
    if (
      name.includes('laptop') ||
      name.includes('notebook')
    ) {
      return 'Procesador de alto rendimiento, pantalla FHD y batería de larga duración ideal para trabajo corporativo.';
    }

    if (name.includes('monitor')) {
      return 'Panel IPS con colores nítidos, tasa de refresco fluida y filtro de protección ocular para largas jornadas.';
    }

    if (name.includes('audifono')) {
      return 'Aislamiento acústico pasivo, micrófono HD integrado y almohadillas confortables de memoria.';
    }

    return 'Equipamiento tecnológico corporativo de alta calidad con garantía y soporte directo.';

  }
  categories = computed(() =>
    Array.from(new Set(
      this.products()
        .map(p => p.categoria?.trim())
        .filter((c): c is string => !!c)
    )).sort((a, b) => a.localeCompare(b, 'es'))
  );

  filteredProducts = computed(() => {
    const query = this.searchQuery().toLowerCase().trim();
    const category = this.selectedCategory();

    return this.products().filter(p => {
      const nombre = (p.nombre || '').toLowerCase();
      const categoria = (p.categoria || '').toLowerCase();

      return (
        nombre.includes(query) ||
        categoria.includes(query)
      ) && (
        !category ||
        p.categoria === category
      );
    });
  });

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
    this.cart().reduce(
      (sum, item) =>
        sum + (item.product.precio || 0) * item.quantity,
      0
    )
  );

  totalItemsCount = computed(() =>
    this.cart().reduce(
      (sum, item) => sum + item.quantity,
      0
    )
  );

  ngOnInit(): void {
    const account = this.msal.instance.getActiveAccount();
    if (!account || !account.homeAccountId || !account.tenantId || !account.localAccountId) {
      this.errorMessage.set('No existe una sesión activa. Inicia sesión nuevamente.');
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
    this.pendingCheckSubscription?.unsubscribe();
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
      this.pendingCheckSubscription ||
      !this.paymentPending()
    ) return;

    this.pendingCheckSubscription = interval(2500)
      .pipe(take(8))
      .subscribe({

        next: () => {
          if (this.paymentPending()) {
            this.loadOrders();
          } else {
            this.pendingCheckSubscription?.unsubscribe();
            this.pendingCheckSubscription = undefined;
          }
        },
        complete: () => {
          this.pendingCheckSubscription = undefined;
          if (this.paymentPending()) {
            this.paymentNotice.set(
              'El pedido aún no figura como PAGADO. Tu carrito está protegido. Puedes usar «Sincronizar DB» para volver a consultar el servidor.'
            );
          }
        }
      });
  }
  private restoreBrowserState(): void {
    if (typeof window === 'undefined' || !this.hasActiveSession()) return;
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
      const pendingId = Number(
        window.sessionStorage.getItem(
          this.pendingOrderStorageKey
        )
      );

      if (
        pendingId > 0 &&
        Number.isFinite(pendingId)
      ) {
        this.lastOrderId.set(pendingId);
        this.paymentPending.set(true);
        this.paymentNotice.set(
          `Hay un pago pendiente de verificación para la orden #${pendingId}. Revisa su estado antes de modificar el carrito.`
        );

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
    if (typeof window === 'undefined' || !this.hasActiveSession()) return;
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
    this.paymentReturnDetected.set(true);
    this.activeSubTab.set('history');
    if (
      payment === 'rejected' ||
      payment === 'aborted' ||
      payment === 'error'
    ) {

      this.paymentNotice.set(
        'Webpay informó que el pago no terminó normalmente. Comprobaremos el pedido en el servidor antes de permitir otro intento.'
      );
    } else if (payment === 'pending') {

      this.paymentNotice.set(
        'La transacción requiere verificación. No pagues de nuevo: consultaremos el estado real del pedido.'
      );
    } else {
      this.paymentNotice.set(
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
    if (!this.paymentPending()) return;
    const orderId = this.lastOrderId();
    if (orderId == null) return;
    const order = allOrders.find(
      o => Number(o.id) === Number(orderId)
    );
    if (!order) {
      if (this.paymentReturnDetected()) {
        this.paymentNotice.set(
          'No fue posible verificar la orden todavía. Usa «Sincronizar DB»; el carrito permanece guardado.'
        );
      }
      return;
    }
    const status = String(order.estado || '')
      .toUpperCase();
    if (status === 'PAGADO') {
      this.clearVerifiedPurchase();
    } else if (
      ['CANCELADO', 'RECHAZADO', 'ANULADO'].includes(status)
    ) {
      this.paymentPending.set(false);
      this.paymentReturnDetected.set(false);
      if (typeof window !== 'undefined') {

        window.sessionStorage.removeItem(
          this.pendingOrderStorageKey
        );

      }
      this.paymentNotice.set(
        'El servidor informa que el pago no fue aprobado. Se conservó tu carrito y empresa; puedes volver a intentarlo.'
      );
    } else if (this.paymentReturnDetected()) {
      this.paymentNotice.set(
        `La orden #${orderId} figura como «${status}» en la API. Aún no podemos confirmar el pago. Sincroniza el historial después de que el backend procese Webpay.`
      );

    }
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

  payWithWebpay(): void {
    if (!this.hasActiveSession() || this.loading() ||
        this.paymentPending() || !this.cart().length) return;

    this.loading.set(true);
    this.errorMessage.set(null);

    // Consultar el catálogo real antes de crear la orden.
    this.ordersService.getProducts().pipe(take(1)).subscribe({
      next: data => {
        if (!this.hasActiveSession()) {
          this.loading.set(false);
          return;
        }
        if (!Array.isArray(data)) {
          this.loading.set(false);
          this.errorMessage.set('No se pudo verificar el catálogo. No se inició el pago.');
          return;
        }

        const catalog: ExtendedProduct[] = data.map(p => ({
          ...p,
          imagenUrl: this.getRealProductImage(p),
          descripcion: this.getProductDescription(p)
        }));
        this.products.set(catalog);
        const updated: ExtendedCartItem[] = [];
        const issues: string[] = [];
        const seen = new Set<number>();
        let priceChanged = false;
        let total = 0;

        for (const item of this.cart()) {
          const id = item.product.id;
          if (typeof id !== 'number' || !Number.isSafeInteger(id) ||
              id <= 0 || seen.has(id)) {
            issues.push('Hay productos inválidos o repetidos. Retíralos del carrito.');
            updated.push(item);
            continue;
          }
          seen.add(id);
          const product = catalog.find(p => p.id === id);
          if (!product) {
            issues.push(`${item.product.nombre} ya no está disponible. Retíralo del carrito.`);
            updated.push(item);
            continue;
          }
          if (!Number.isSafeInteger(product.precio) || product.precio < 0 ||
              !Number.isSafeInteger(product.stock) || product.stock < 0) {
            issues.push(`No se pudo validar el precio o stock de ${product.nombre}.`);
            updated.push(item);
            continue;
          }
          updated.push({ product, quantity: item.quantity });
          if (!Number.isSafeInteger(item.quantity) || item.quantity <= 0) {
            issues.push(`La cantidad de ${product.nombre} no es válida. Retíralo y agrégalo nuevamente.`);
            continue;
          }
          if (item.quantity > product.stock) {
            issues.push(`${product.nombre}: solo hay ${product.stock} unidades disponibles. Ajusta o retira el producto.`);
          }
          if (item.product.precio !== product.precio) priceChanged = true;
          total += product.precio * item.quantity;
        }

        this.cart.set(updated);
        this.saveCart();
        this.loading.set(false);

        if (issues.length) {
          this.errorMessage.set(issues.join(' '));
          return;
        }
        if (!Number.isSafeInteger(total) || total <= 0) {
          this.errorMessage.set('El monto total no es válido para Webpay.');
          return;
        }
        if (priceChanged) {
          this.errorMessage.set('El precio de uno o más productos cambió. Revisa el nuevo total y confirma el pago nuevamente.');
          return;
        }

        this.beginWebpayPayment();
      },
      error: () => {
        this.loading.set(false);
        if (this.hasActiveSession()) {
          this.errorMessage.set('No se pudo comprobar el catálogo actualizado. Intenta nuevamente; no se inició el pago.');
        }
      }
    });
  }

  private beginWebpayPayment(): void {
    if (!this.hasActiveSession()) return;
    // Una orden de la versión anterior no tiene identidad de propietario.
    // No iniciar otro pago en esta pestaña hasta verificarla en el servidor.
    try {
      if (typeof window !== 'undefined' &&
          window.sessionStorage.getItem('pedidos360_orden_webpay_pendiente')) {
        this.errorMessage.set('Existe un pago pendiente de la versión anterior. Solicita su verificación antes de volver a pagar.');
        return;
      }
    } catch {
      this.errorMessage.set('No fue posible comprobar el almacenamiento de la sesión. No se inició el pago.');
      return;
    }
    if (
      this.loading() ||
      this.paymentPending() ||
      this.cart().length === 0
    ) return;
    if (!this.empresaNombre().trim()) {
      this.errorMessage.set(
        'Debes seleccionar una empresa antes de realizar el pago.'
      );
      return;
    }
    this.loading.set(true);
    this.errorMessage.set(null);
    const clienteClean = this.empresaNombre().trim();
    const montoTotal = this.totalAmount();
    const cantidadTotal = this.totalItemsCount();
    const detalleString = JSON.stringify(

      this.cart().map(item => ({
        productId: item.product.id,
        nombre: item.product.nombre,
        quantity: item.quantity,
        price: item.product.precio
      }))
    );

    const firstItem = this.cart()[0];
    this.saveOrderDetailToCache(
      undefined,
      clienteClean,
      montoTotal,
      detalleString,
      cantidadTotal,
      firstItem.product.nombre
    );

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
    this.ordersService.createOrder(orderPayload).subscribe({
      next: createdOrder => {
        if (!this.hasActiveSession()) {
          this.loading.set(false);
          return;
        }
        if (createdOrder.id == null) {
          this.loading.set(false);
          this.errorMessage.set(
            'La API no devolvió el ID del pedido. No se inició Webpay.'
          );
          return;
        }
        this.lastOrderId.set(
          Number(createdOrder.id)
        );

        this.saveOrderDetailToCache(
          Number(createdOrder.id),
          clienteClean,
          montoTotal,
          detalleString,
          cantidadTotal,
          firstItem.product.nombre
        );

        const paymentPayload = {
          orderId: createdOrder.id,
          amount: montoTotal,
          totalAmount: montoTotal,
          items: this.cart().map(item => ({
            productId: item.product.id,
            quantity: item.quantity,
            price: item.product.precio
          }))
        };

        this.paymentService
          .initiateWebpay(paymentPayload)
          .subscribe({

            next: (res: any) => {
              if (!this.hasActiveSession()) {
                this.loading.set(false);
                return;
              }
              const webpayUrl =
                res?.url || res?.urlWebpay;
              const webpayToken =
                res?.token || res?.token_ws;
              if (
                !webpayUrl ||
                !webpayToken
              ) {
                this.loading.set(false);
                this.errorMessage.set(
                  'Webpay no devolvió una URL y token válidos. No se confirmó el pago.'
                );
                return;
              }
              this.paymentPending.set(true);
              this.saveCart();
              if (typeof window !== 'undefined') {
                window.sessionStorage.setItem(
                  this.pendingOrderStorageKey,
                  String(createdOrder.id)
                );

              }
              try {

                this.paymentService.redirectToWebpay(
                  webpayUrl,
                  webpayToken
                );

              } catch (err) {
                this.paymentPending.set(false);
                this.loading.set(false);
                if (typeof window !== 'undefined') {
                  window.sessionStorage.removeItem(
                    this.pendingOrderStorageKey
                  );
                }
                this.errorMessage.set(
                  'No fue posible redirigir a Webpay. No se confirmó el pago.'
                );
              }
            },
            error: err => {
              this.loading.set(false);
              console.error(
                'Error Webpay API:',
                err
              );
              this.errorMessage.set(
                'Error al iniciar Webpay. No se confirmó el pago y se conservó el carrito.'
              );
            }
          });
      },
      error: err => {
        this.loading.set(false);
        console.error(
          'Error orden Neon DB:',
          err
        );
        this.errorMessage.set(
          'No se pudo registrar la orden en Neon DB.'
        );
      }
    });
  }
  closeSuccessModal(): void {
    this.orderSuccess.set(false);
    this.setSubTab('history');
  }
}