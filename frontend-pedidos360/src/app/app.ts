import { productImage, fallbackProductImage } from './utils/product-view.util';
import { ToastService } from './services/toast.service';
import { Component, OnInit, inject, PLATFORM_ID, ChangeDetectorRef, DestroyRef } from '@angular/core';
import { CommonModule, isPlatformBrowser } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { MsalService, MsalBroadcastService } from '@azure/msal-angular';
import { AccountInfo, InteractionStatus } from '@azure/msal-browser';
import { firstValueFrom, Subject } from 'rxjs';
import { filter, finalize, takeUntil } from 'rxjs/operators';
import { takeUntilDestroyed } from '@angular/core/rxjs-interop';
import { loginRequest } from './auth-config';
import { OrdersService } from './services/orders.service';
import { ExtendedOrder, OrderItemDetail, OrderStatus } from './models/order.model';
import { Product } from './models/product.model';

import {
  calculateOrderTotal,
  validateOrderSelection,
  validateProductForm
} from './utils/form-validation.util';
import { resolveOrderItems, orderSummary } from './utils/order-items.util';
import { CustomerViewComponent } from './components/customer-view/customer-view';
import { MessagingDashboardComponent } from './components/messaging-dashboard/messaging-dashboard';

import {
  listCompanies,
  filterOrders,
  getValidOrders,
  sumOrderAmounts,
  countActiveOrders,
  countCompletedOrders,
  averageOrderAmount,
  mergeOrderAuditLogs
} from './utils/order-view.util';

import type { AuditLog } from './utils/order-view.util';

export type { AuditLog } from './utils/order-view.util';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [
    CommonModule,
    FormsModule,
    CustomerViewComponent,
    MessagingDashboardComponent
  ],
  templateUrl: './app.html',
  styleUrl: './app.css'
})
export class App implements OnInit {
  private msalService = inject(MsalService);
  private msalBroadcastService = inject(MsalBroadcastService);
  private ordersService = inject(OrdersService);
  private platformId = inject(PLATFORM_ID);
  private cdr = inject(ChangeDetectorRef);
  private authReady = false;

  private readonly destroyRef = inject(DestroyRef);
  private readonly sessionEnded$ = new Subject<void>();

  private sessionIdentity = '';
  private sessionInvalidated = false;

  isLoggedIn = false;
  userName = '';
  userEmail = '';
  userRole: 'Admin' | 'Operador' | 'Cliente' | 'Sin rol' = 'Sin rol';
  activeTab = 'store';

  products: Product[] = [];
  orders: ExtendedOrder[] = [];
  sessionAuditLogs: AuditLog[] = [];

  // Filtros en Gestión de Pedidos
  companySearchFilter = '';
  selectedCompanyFilter = '';
  selectedStatusFilter = '';

  // Modal de Detalle de Compra por Empresa
  detailOrder: ExtendedOrder | null = null;
  detailItems: OrderItemDetail[] = [];

  // Formulario Crear Pedido
  newCliente = '';
  selectedProductId: number | null = null;
  selectedCantidad = 1;
  newMonto: number | null = null;
  showCreateForm = false;
  errorMessage = '';

  // Formulario Crear Producto (con imagenUrl y descripcion)
  newProdNombre = '';
  newProdCategoria = '';
  newProdPrecio: number | null = null;
  newProdStock: number | null = null;
  newProdImagenUrl = '';
  newProdDescripcion = '';
  showProdForm = false;
  prodErrorMessage = '';
  isSavingProduct = false;

  // Edición Producto (Catálogo)
  editingProductId: number | null = null;
  editProdNombre = '';
  editProdCategoria = '';
  editProdPrecio: number | null = null;
  editProdStock: number | null = null;
  editProdImagenUrl = '';
  editProdDescripcion = '';

  // Edición Pedido (Pedidos)
  editingOrderId: number | null = null;
  editCliente = '';
  editProductId: number | null = null;
  editCantidad = 1;
  editMonto = 0;
  editErrorMessage = '';
  isSavingOrder = false;

  readonly toastService = inject(ToastService);

  editProdErrorMessage = '';
  editOrderItemsAllowed = false;

  private editingOrderSnapshot: ExtendedOrder | null = null;

  // Modal de Confirmación / Alerta
  showModal = false;
  modalTitle = '';
  modalMessage = '';
  modalType: 'confirm' | 'alert' = 'confirm';
  onModalConfirm: (() => void) | null = null;

  async ngOnInit(): Promise<void> {
    if (!isPlatformBrowser(this.platformId)) return;

    try {
      await this.msalService.instance.initialize();

      // Resolver el retorno de Microsoft antes de consultar la API.
      const result = await firstValueFrom(
        this.msalService.handleRedirectObservable()
      );

      if (result?.account) {
        this.msalService.instance.setActiveAccount(result.account);
      }

      // Esperar a que MSAL termine cualquier interacción de autenticación.
      await firstValueFrom(
        this.msalBroadcastService.inProgress$.pipe(
          filter(status => status === InteractionStatus.None)
        )
      );

      this.authReady = true;
      this.checkAccount();

      this.msalBroadcastService.msalSubject$.pipe(
        takeUntilDestroyed(this.destroyRef)
      ).subscribe(() => {
        this.validateSession();
      });

      // Ejecutar la carga inicial una sola vez y con una cuenta activa.
      if (this.isLoggedIn) {
        this.syncDatabase();
      }
    } catch (err) {
      this.authReady = false;

      console.error(
        'Error al inicializar la autenticacion de Microsoft:',
        err
      );

      this.notifyError(
        'Error de autenticacion',
        'No se pudo inicializar Microsoft. Recarga la pagina para volver a intentarlo.'
      );

      this.cdr.markForCheck();
    }
  }

  private getAccountIdentity(account: AccountInfo | null): string {

    if (
      !account ||
      !account.homeAccountId ||
      !account.localAccountId ||
      !account.tenantId
    ) {
      return '';
    }

    const roles = Array.isArray(account.idTokenClaims?.roles)
      ? [...account.idTokenClaims.roles].sort()
      : [];

    return JSON.stringify([
      account.tenantId,
      account.homeAccountId,
      account.localAccountId,
      roles
    ]);
  }

  private hasCurrentSession(): boolean {

    if (
      !this.authReady ||
      !this.isLoggedIn ||
      this.sessionInvalidated ||
      !this.sessionIdentity
    ) {
      return false;
    }

    return this.getAccountIdentity(
      this.msalService.instance.getActiveAccount()
    ) === this.sessionIdentity;
  }

  private invalidateSession(message?: string): void {

    if (this.sessionInvalidated) return;

    this.sessionInvalidated = true;
    this.sessionIdentity = '';
    this.authReady = false;

    this.isLoggedIn = false;
    this.userName = '';
    this.userEmail = '';
    this.userRole = 'Sin rol';
    this.activeTab = 'store';

    this.orders = [];
    this.products = [];
    this.sessionAuditLogs = [];

    this.detailOrder = null;
    this.detailItems = [];

    this.editingOrderId = null;
    this.editingOrderSnapshot = null;
    this.editOrderItemsAllowed = false;
    this.editingProductId = null;

    this.showCreateForm = false;
    this.showProdForm = false;

    this.newCliente = '';
    this.editCliente = '';

    this.newProdNombre = '';
    this.newProdDescripcion = '';
    this.editProdNombre = '';
    this.editProdDescripcion = '';

    this.errorMessage = '';
    this.editErrorMessage = '';
    this.prodErrorMessage = '';
    this.editProdErrorMessage = '';

    this.clearOrderFilters();
    this.closeModal();

    this.modalTitle = '';
    this.modalMessage = '';

    this.sessionEnded$.next();

    this.toastService.cerrar();

    if (message) {
      this.notifyError('Sesion modificada', message);
    }

    this.cdr.markForCheck();
  }

  private validateSession(): void {

    if (!this.sessionIdentity || this.sessionInvalidated) return;

    if (!this.hasCurrentSession()) {

      this.invalidateSession(
        'La cuenta activa o sus permisos cambiaron. Vuelve a ingresar para continuar.'
      );
    }
  }

  get isAdmin(): boolean {
    return this.hasCurrentSession() &&
      this.userRole === 'Admin';
  }

  get isCustomer(): boolean {
    return this.hasCurrentSession() &&
      this.userRole === 'Cliente';
  }

  get canManageOrders(): boolean {
    return this.hasCurrentSession() &&
      (this.userRole === 'Admin' || this.userRole === 'Operador');
  }

  syncDatabase(): void {
    // La tienda cliente carga sus propios datos.
    if (!this.canManageOrders) return;
    this.loadOrders();
    this.loadProducts();
  }

  loadOrders(): void {
    if (!this.canManageOrders) return;

    this.ordersService.getOrders().pipe(takeUntil(this.sessionEnded$)).subscribe({
      next: (data) => {
        if (!this.hasCurrentSession()) return;
        this.orders = (data || [])
          .map(o => ({
            ...o,
            cliente: o.cliente || 'Sin Empresa',
            monto: o.monto ?? o.total ?? 0
          }))
          .sort((a, b) => (b.id ?? 0) - (a.id ?? 0));
        this.cdr.detectChanges();
      },
      error: (err) => {
        if (!this.hasCurrentSession()) return;
        if (this.canManageOrders) {
          this.notifyError('Error al cargar pedidos', 'No se pudo actualizar el listado de pedidos. Verifica la conexion y vuelve a sincronizar.');
        }

        console.error('Error al obtener pedidos de Neon DB:', err);
      }
    });
  }

  loadProducts(): void {
    if (!this.canManageOrders) return;
    this.ordersService.getProducts().pipe(takeUntil(this.sessionEnded$)).subscribe({
      next: (data) => {
        if (!this.hasCurrentSession()) return;
        this.products = (data || []).sort((a, b) => a.id - b.id);
        if (this.detailOrder) this.detailItems = this.extractOrderItems(this.detailOrder);
        this.cdr.detectChanges();
      },
      error: (err) => {
        if (!this.hasCurrentSession()) return;
        if (this.canManageOrders) {
          this.notifyError('Error al cargar productos', 'No se pudo actualizar el catalogo. Verifica la conexion y vuelve a sincronizar.');
        }

        console.error('Error al obtener productos de Neon DB:', err);
      }
    });
  }

  checkAccount(): void {

    if (this.sessionInvalidated) return;

    if (this.sessionIdentity && !this.hasCurrentSession()) {
      this.validateSession();
      return;
    }
    if (!isPlatformBrowser(this.platformId)) return;

    const accounts = this.msalService.instance.getAllAccounts();
    const activeAccount =
      this.msalService.instance.getActiveAccount() ||
      (accounts.length === 1 ? accounts[0] : null);

    if (activeAccount) {
      this.msalService.instance.setActiveAccount(activeAccount);
      this.sessionIdentity = this.getAccountIdentity(activeAccount);

      if (!this.sessionIdentity) {

        this.invalidateSession(
          'Microsoft no proporciono una identidad de cuenta valida.'
        );

        return;
      }

      this.isLoggedIn = true;
      this.userName = activeAccount.name || activeAccount.username;

      const claims = activeAccount.idTokenClaims as any;
      const rawEmail = (
        claims?.preferred_username ||
        claims?.email ||
        activeAccount.username ||
        ''
      ).toLowerCase().trim();
      this.userEmail = rawEmail;

      // Los roles provienen del ID token emitido por Microsoft Entra ID.
      const roles = activeAccount.idTokenClaims?.roles ?? [];

      if (roles.includes('Admin')) {
        this.userRole = 'Admin';
        if (!['orders', 'catalog', 'reports'].includes(this.activeTab)) {
          this.activeTab = 'orders';
        }
      } else if (roles.includes('Operador')) {
        this.userRole = 'Operador';
        this.activeTab = 'orders';
      } else if (roles.includes('Cliente')) {
        this.userRole = 'Cliente';
        this.activeTab = 'store';
      } else {
        this.userRole = 'Sin rol';
        this.activeTab = 'store';
      }
    } else {
      this.isLoggedIn = false;
      this.userName = '';
      this.userEmail = '';
      this.orders = [];
      this.products = [];
      this.userRole = 'Sin rol';
      this.activeTab = 'store';
    }

    this.cdr.detectChanges();
  }

  setTab(tab: string): void {
    if (!this.canManageOrders) return;
    if (tab !== 'orders' && !(this.isAdmin && ['catalog', 'reports'].includes(tab))) return;
    this.activeTab = tab;
    if (tab === 'reports' || tab === 'orders') {
      this.loadOrders();
    }
    if (tab === 'catalog' || tab === 'reports') {
      this.loadProducts();
    }
  }

  openOrderDetail(order: ExtendedOrder): void {
    if (!this.canManageOrders) return;
    this.detailOrder = order;
    this.detailItems = this.extractOrderItems(order);
  }

  closeOrderDetail(): void {
    this.detailOrder = null;
    this.detailItems = [];
  }

  getTotalDetailUnits(): number {
    return this.detailItems.reduce((sum, item) => sum + (Number(item.cantidad) || 0), 0);
  }

  extractOrderItems(order: ExtendedOrder): OrderItemDetail[] {
    return resolveOrderItems(order, this.products);
  }

  getOrderSummaryLabel(order: ExtendedOrder): string {
    return orderSummary(order, this.products);
  }

  get uniqueCompanies(): string[] {
    return listCompanies(this.orders);
  }

  get filteredOrders(): ExtendedOrder[] {
    return filterOrders(
      this.orders,
      this.companySearchFilter,
      this.selectedCompanyFilter,
      this.selectedStatusFilter
    );
  }

  clearOrderFilters(): void {
    this.companySearchFilter = '';
    this.selectedCompanyFilter = '';
    this.selectedStatusFilter = '';
  }

  getProductImage(product: Partial<Product> | null | undefined): string {
    return productImage(product, 'admin');
  }

  onImageError(event: Event): void {
    const img = event.target as HTMLImageElement;
    img.src = fallbackProductImage('admin');
  }

  private logSessionEvent(evento: string, detalle: string): void {
    this.sessionAuditLogs.unshift({
      id: `ses-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      evento,
      usuario: this.userEmail || this.userName || 'Admin',
      timestamp: new Date().toLocaleString('es-CL'),
      detalle,
      origen: 'SESION'
    });
  }

  openConfirmModal(title: string, message: string, action: () => void): void {
    this.modalTitle = title;
    this.modalMessage = message;
    this.modalType = 'confirm';
    this.onModalConfirm = action;
    this.showModal = true;
  }

  openAlertModal(title: string, message: string): void {

    if (this.sessionInvalidated) return;
    this.modalTitle = title;
    this.modalMessage = message;
    this.modalType = 'alert';
    this.onModalConfirm = null;
    this.showModal = true;
  }

  closeModal(): void {
    this.showModal = false;
    this.onModalConfirm = null;
  }

  private notifySuccess(
    titulo: string,
    mensaje: string
  ): void {

    if (!this.canManageOrders) return;

    this.toastService.mostrar({
      titulo,
      mensaje,
      tipo: 'success',
      duracion: 3500
    });
  }

  private notifyError(
    titulo: string,
    mensaje: string
  ): void {

    this.toastService.mostrar({
      titulo,
      mensaje,
      tipo: 'error',
      duracion: 6000
    });
  }

  get isMutationBusy(): boolean {
    return this.isSavingOrder || this.isSavingProduct;
  }

  private async runMutation(
    type: 'order' | 'product',
    action: () => Promise<void>
  ): Promise<void> {

    if (this.isMutationBusy) return;

    if (type === 'order') {
      this.isSavingOrder = true;
    } else {
      this.isSavingProduct = true;
    }

    this.cdr.markForCheck();

    try {

      await action();

    } catch (err) {

      console.error('Error en operacion administrativa:', err);

      this.openAlertModal(
        'Error',
        'No se pudo completar la operacion. Sincronice los datos antes de reintentar.'
      );

    } finally {

      if (type === 'order') {
        this.isSavingOrder = false;
      } else {
        this.isSavingProduct = false;
      }

      this.cdr.markForCheck();

    }
  }

  executeModalAction(): void {

    if (this.isMutationBusy) return;

    const action = this.onModalConfirm;

    this.closeModal();

    if (action) {
      action();
    }
  }

  toggleCreateForm(): void {
    if (!this.isAdmin || this.isMutationBusy) return;
    this.showCreateForm = !this.showCreateForm;
    this.errorMessage = '';
  }

  onProductSelect(): void {
    const prod = this.products.find(
      p => p.id === this.selectedProductId
    );

    this.newMonto = calculateOrderTotal(
      prod,
      this.selectedCantidad
    );
  }

  createOrder(): void {

    if (!this.isAdmin || this.isMutationBusy) return;

    this.errorMessage = '';

    if (!this.newCliente.trim()) {
      this.errorMessage =
        'Debe ingresar el nombre de la empresa o cliente.';
      return;
    }

    const prod = this.products.find(
      p => p.id === this.selectedProductId
    );

    if (!prod) {
      this.errorMessage =
        'Debe seleccionar un producto existente del catalogo.';
      return;
    }

    const validation = validateOrderSelection(
      prod,
      this.selectedCantidad
    );

    if (validation.ok === false) {
      this.errorMessage = validation.error;
      return;
    }

    const calculatedMonto = validation.total;

    const newOrderPayload: ExtendedOrder = {
      cliente: this.newCliente.trim(),
      monto: calculatedMonto,
      estado: 'CREADO',
      fecha: new Date().toISOString().split('T')[0],
      productoId: prod.id,
      productoNombre: prod.nombre,
      cantidad: this.selectedCantidad,
      detalleProductos:
        `${prod.nombre} (x${this.selectedCantidad})`
    };

    this.isSavingOrder = true;

    this.ordersService.createOrder(newOrderPayload).pipe(
      takeUntil(this.sessionEnded$),
      finalize(() => {
        this.isSavingOrder = false;
        this.cdr.markForCheck();
      })
    ).subscribe({

      next: (createdOrder) => {
        if (!this.hasCurrentSession()) return;

        this.logSessionEvent(
          'OrderCreated',
          `Pedido #${createdOrder.id} creado para ${createdOrder.cliente} por $${calculatedMonto.toLocaleString('es-CL')}`
        );

        this.newCliente = '';
        this.selectedProductId = null;
        this.selectedCantidad = 1;
        this.newMonto = null;
        this.showCreateForm = false;

        this.notifySuccess('Pedido creado', 'El pedido fue registrado correctamente.');

        this.loadOrders();
      },

      error: (err) => {
        if (!this.hasCurrentSession()) return;
        this.errorMessage =
          'No se pudo confirmar el registro del pedido. Sincroniza antes de volver a intentarlo.';

        console.error(err);
        this.cdr.markForCheck();
      }

    });
  }

  canAdvanceOrder(order: ExtendedOrder): boolean {
    if (!this.canManageOrders) return false;
    const current = (order.estado || '').toUpperCase();
    // Aceptar un pedido aún modifica stock desde Angular.
    // Hasta trasladar esa operación al backend, solo Admin puede aceptarlo.
    if (current === 'CREADO' && !this.isAdmin) return false;
    return ['CREADO', 'PAGADO', 'ACEPTADO', 'EN_PREPARACIÓN', 'DESPACHADO'].includes(current);
  }

  advanceStatus(order: ExtendedOrder): void {

    if (
      this.isMutationBusy ||
      !this.canAdvanceOrder(order) ||
      !order.id
    ) {
      return;
    }

    const id = order.id;

    const currentOrder = this.orders.find(
      item => item.id === id
    );

    if (
      !currentOrder ||
      currentOrder.estado !== order.estado
    ) {
      return;
    }

    const current =
      (currentOrder.estado || '').toUpperCase();

    const sequence: Record<string, OrderStatus> = {
      'CREADO': 'ACEPTADO',
      'PAGADO': 'EN_PREPARACIÓN',
      'ACEPTADO': 'EN_PREPARACIÓN',
      'EN_PREPARACIÓN': 'DESPACHADO',
      'DESPACHADO': 'ENTREGADO'
    };

    const nextState = sequence[current];

    if (!nextState) return;

    void this.runMutation('order', async () => {

      let stockSyncFailed = false;

      try {

        await firstValueFrom(
          this.ordersService.updateStatus(id, nextState)
        );

        if (!this.hasCurrentSession()) return;

      } catch (err) {

        console.error('Error al actualizar estado:', err);

        this.openAlertModal(
          'Error de sincronizacion',
          `No se pudo confirmar el estado del Pedido #${id}. Sincronice antes de reintentar.`
        );

        return;
      }

      // Actualizar la vista despues de la respuesta del backend.

      this.orders = this.orders.map(item =>
        item.id === id
          ? { ...item, estado: nextState }
          : item
      );

      this.logSessionEvent(
        `Order${nextState}`,
        `Pedido #${id} (${currentOrder.cliente}) cambio de ${current} a ${nextState}`
      );

      // Conservar temporalmente la logica existente de stock.
      // Debe confirmarse posteriormente con el backend.

      if (
        nextState === 'ACEPTADO' &&
        currentOrder.productoId
      ) {

        const prod = this.products.find(
          p => Number(p.id) === Number(currentOrder.productoId)
        );

        if (prod) {

          const qty = currentOrder.cantidad || 1;
          const updatedStock = Math.max(0, prod.stock - qty);

          try {

            await firstValueFrom(
              this.ordersService.updateProduct(
                prod.id,
                { ...prod, stock: updatedStock }
              )
            );

            if (!this.hasCurrentSession()) return;

            this.products = this.products.map(item =>
              item.id === prod.id
                ? { ...item, stock: updatedStock }
                : item
            );

          } catch (err) {

            stockSyncFailed = true;

            console.error('Error al sincronizar stock:', err);

            this.openAlertModal(
              'Actualizacion parcial',
              `El Pedido #${id} cambio de estado, pero no se pudo confirmar el stock. Revise el inventario antes de continuar.`
            );

          }

          this.loadProducts();

        }
      }

      if (!stockSyncFailed) { this.notifySuccess('Estado actualizado', 'El estado del pedido fue actualizado correctamente.'); }

      this.loadOrders();

    });
  }

  cancelOrder(order: ExtendedOrder): void {

    if (
      !this.isAdmin ||
      this.isMutationBusy ||
      !order.id
    ) {
      return;
    }

    const id = order.id;

    const currentOrder = this.orders.find(
      item => item.id === id
    );

    if (!currentOrder) return;

    const estado =
      (currentOrder.estado || '').toUpperCase();

    if (
      estado === 'ENTREGADO' ||
      estado === 'CANCELADO'
    ) {
      return;
    }

    void this.runMutation('order', async () => {

      try {

        await firstValueFrom(
          this.ordersService.updateStatus(id, 'CANCELADO')
        );

        if (!this.hasCurrentSession()) return;

        this.orders = this.orders.map(item =>
          item.id === id
            ? { ...item, estado: 'CANCELADO' }
            : item
        );

        this.logSessionEvent(
          'OrderCancelled',
          `Pedido #${id} (${currentOrder.cliente}) fue cancelado`
        );

        this.notifySuccess('Pedido cancelado', 'El pedido fue cancelado correctamente.');

        this.loadOrders();

      } catch (err) {

        console.error('Error al cancelar pedido:', err);

        this.openAlertModal(
          'Error',
          `No se pudo confirmar la cancelacion del Pedido #${id}.`
        );

      }
    });
  }

  deleteOrder(id?: number): void {

    if (
      !this.isAdmin ||
      this.isMutationBusy ||
      !id ||
      !this.orders.some(item => item.id === id)
    ) {
      return;
    }

    const orderId = id;

    this.openConfirmModal(
      'Confirmar eliminacion',
      `¿Esta seguro de eliminar permanentemente el Pedido #${orderId} de la base de datos?`,

      () => {

        if (
          !this.isAdmin ||
          this.isMutationBusy ||
          !this.orders.some(item => item.id === orderId)
        ) {
          return;
        }

        void this.runMutation('order', async () => {

          try {

            await firstValueFrom(
              this.ordersService.deleteOrder(orderId)
            );

            if (!this.hasCurrentSession()) return;

            this.orders = this.orders.filter(
              item => item.id !== orderId
            );

            this.logSessionEvent(
              'OrderDeleted',
              `Pedido #${orderId} eliminado de Neon DB`
            );

            this.notifySuccess('Pedido eliminado', 'El pedido fue eliminado correctamente.');

            this.loadOrders();

          } catch (err) {

            console.error('Error al eliminar pedido:', err);

            this.openAlertModal(
              'Error',
              `No se pudo confirmar la eliminacion del Pedido #${orderId}.`
            );

          }
        });
      }
    );
  }

  private canEditOrderItems(order: ExtendedOrder): boolean {

    if ((order.estado || '').toUpperCase() !== 'CREADO') {
      return false;
    }

    if (!this.products.some(p => p.id === order.productoId)) {
      return false;
    }

    if (
      typeof order.cantidad !== 'number' ||
      !Number.isSafeInteger(order.cantidad) ||
      order.cantidad <= 0
    ) {
      return false;
    }

    if (
      [
        order.items,
        order.productos,
        order.orderItems,
        order.parsedItems
      ].some(items =>
        Array.isArray(items) && items.length > 0
      )
    ) {
      return false;
    }

    const detail = (order.detalleProductos || '').trim();

    const name =
      order.productoNombre ||
      this.products.find(
        p => p.id === order.productoId
      )?.nombre;

    return !detail ||
      detail === `${name} (x${order.cantidad})`;
  }

  startEdit(order: ExtendedOrder): void {

    if (
      !this.isAdmin ||
      this.isMutationBusy ||
      !order.id
    ) {
      return;
    }

    this.editingOrderId = order.id;

    this.editingOrderSnapshot = { ...order };

    this.editOrderItemsAllowed =
      this.canEditOrderItems(order);

    this.editCliente = order.cliente;
    this.editProductId = order.productoId ?? null;
    this.editCantidad = order.cantidad ?? 1;
    this.editMonto = order.monto ?? order.total ?? 0;
    this.editErrorMessage = '';
  }

  onEditProductOrCantidadChange(): void {
    this.editErrorMessage = '';
    this.recalculateEditMonto();
  }

  recalculateEditMonto(): void {

    const original = this.editingOrderSnapshot;

    if (!original) return;

    if (
      !this.editOrderItemsAllowed ||
      (
        this.editProductId === (original.productoId ?? null) &&
        this.editCantidad === (original.cantidad ?? 1)
      )
    ) {
      this.editMonto =
        original.monto ?? original.total ?? 0;

      return;
    }

    const prod = this.products.find(
      p => p.id === this.editProductId
    );

    this.editMonto = calculateOrderTotal(
      prod,
      this.editCantidad
    ) ?? 0;
  }

  cancelEdit(): void {

    if (this.isMutationBusy) return;

    this.editingOrderId = null;
    this.editingOrderSnapshot = null;
    this.editOrderItemsAllowed = false;
    this.editErrorMessage = '';
  }

  saveEdit(order: ExtendedOrder): void {

    if (
      !this.isAdmin ||
      this.isMutationBusy ||
      !order.id ||
      this.editingOrderId !== order.id ||
      !this.editingOrderSnapshot
    ) {
      return;
    }

    this.editErrorMessage = '';

    if (!this.editCliente.trim()) {
      this.editErrorMessage =
        'Debe ingresar una empresa o cliente valido.';
      return;
    }

    const original = this.editingOrderSnapshot;

    const itemsChanged =
      this.editProductId !== (original.productoId ?? null) ||
      this.editCantidad !== (original.cantidad ?? 1);

    const updatedOrder: ExtendedOrder = {
      ...order,
      cliente: this.editCliente.trim()
    };

    if (itemsChanged) {

      if (
        !this.editOrderItemsAllowed ||
        !this.canEditOrderItems(order)
      ) {
        this.editErrorMessage =
          'Este pedido conserva sus productos, cantidades y monto originales.';

        return;
      }

      const prod = this.products.find(
        p => p.id === this.editProductId
      );

      if (!prod) {
        this.editErrorMessage =
          'Debe seleccionar un producto existente del catalogo.';
        return;
      }

      const validation = validateOrderSelection(
        prod,
        this.editCantidad
      );

      if (validation.ok === false) {
        this.editErrorMessage = validation.error;
        return;
      }

      Object.assign(updatedOrder, {
        productoId: prod.id,
        productoNombre: prod.nombre,
        cantidad: this.editCantidad,
        monto: validation.total,
        total: validation.total,
        detalleProductos:
          `${prod.nombre} (x${this.editCantidad})`
      });
    }

    this.isSavingOrder = true;

    this.ordersService.updateOrder(
      order.id,
      updatedOrder
    ).pipe(

      takeUntil(this.sessionEnded$),
      finalize(() => {
        this.isSavingOrder = false;
        this.cdr.markForCheck();
      })

    ).subscribe({

      next: () => {
        if (!this.hasCurrentSession()) return;

        this.logSessionEvent(
          'OrderUpdated',
          `Pedido #${order.id} actualizado (${updatedOrder.cliente})`
        );

        this.editingOrderId = null;
        this.editingOrderSnapshot = null;
        this.editOrderItemsAllowed = false;

        this.notifySuccess('Pedido actualizado', 'Los cambios del pedido fueron guardados correctamente.');

        this.loadOrders();
        this.loadProducts();
      },

      error: (err) => {
        if (!this.hasCurrentSession()) return;

        console.error(
          'Error al actualizar pedido:',
          err
        );

        this.editErrorMessage =
          'No se pudo confirmar la actualizacion. Verifica la conexion y sincroniza antes de reintentar.';

        this.openAlertModal(
          'Error al guardar',
          this.editErrorMessage
        );

        this.cdr.markForCheck();
      }

    });
  }

  toggleProdForm(): void {
    if (!this.isAdmin || this.isMutationBusy) return;
    this.showProdForm = !this.showProdForm;
    this.prodErrorMessage = '';
  }

  createProduct(): void {

    if (!this.isAdmin || this.isMutationBusy) return;

    this.prodErrorMessage = '';

    const validation = validateProductForm({
      nombre: this.newProdNombre,
      precio: this.newProdPrecio,
      stock: this.newProdStock,
      imagenUrl: this.newProdImagenUrl
    });

    if (validation) {
      this.prodErrorMessage = validation;
      return;
    }

    const imagenUrl = this.newProdImagenUrl.trim();

    const payload: Partial<Product> = {
      nombre: this.newProdNombre.trim(),
      categoria: this.newProdCategoria.trim() || 'General',
      precio: Number(this.newProdPrecio),
      stock: Number(this.newProdStock),
      imagenUrl: imagenUrl || undefined,
      descripcion:
        this.newProdDescripcion.trim() || undefined
    };

    this.isSavingProduct = true;

    this.ordersService.createProduct(payload).pipe(
      takeUntil(this.sessionEnded$),
      finalize(() => {
        this.isSavingProduct = false;
        this.cdr.markForCheck();
      })
    ).subscribe({

      next: (created) => {
        if (!this.hasCurrentSession()) return;


        this.logSessionEvent(
          'ProductCreated',
          `Producto "${created.nombre}" agregado al catalogo de Neon DB`
        );

        this.newProdNombre = '';
        this.newProdCategoria = '';
        this.newProdPrecio = null;
        this.newProdStock = null;
        this.newProdImagenUrl = '';
        this.newProdDescripcion = '';

        this.showProdForm = false;

        this.notifySuccess('Producto creado', 'El producto fue agregado al catalogo correctamente.');

        this.loadProducts();
      },

      error: (err) => {
        if (!this.hasCurrentSession()) return;


        this.prodErrorMessage =
          'No se pudo confirmar el registro del producto. Sincroniza antes de volver a intentarlo.';

        console.error(err);
        this.cdr.markForCheck();
      }

    });
  }

  startEditProduct(prod: Product): void {

    if (!this.isAdmin || this.isMutationBusy) return;

    this.editingProductId = prod.id;
    this.editProdErrorMessage = '';

    this.editProdNombre = prod.nombre;
    this.editProdCategoria = prod.categoria || '';
    this.editProdPrecio = prod.precio;
    this.editProdStock = prod.stock;
    this.editProdImagenUrl = prod.imagenUrl || '';
    this.editProdDescripcion = prod.descripcion || '';
  }

  cancelEditProduct(): void {

    if (this.isMutationBusy) return;

    this.editingProductId = null;
    this.editProdErrorMessage = '';
  }

  saveEditProduct(prod: Product): void {

    if (
      !this.isAdmin ||
      this.isMutationBusy ||
      this.editingProductId !== prod.id
    ) {
      return;
    }

    this.editProdErrorMessage = '';

    const validation = validateProductForm({
      nombre: this.editProdNombre,
      precio: this.editProdPrecio,
      stock: this.editProdStock,
      imagenUrl: this.editProdImagenUrl
    });

    if (validation) {
      this.editProdErrorMessage = validation;
      return;
    }

    const imagenUrl = this.editProdImagenUrl.trim();

    const payload: Partial<Product> = {
      id: prod.id,
      nombre: this.editProdNombre.trim(),
      categoria: this.editProdCategoria.trim() || 'General',
      precio: Number(this.editProdPrecio),
      stock: Number(this.editProdStock),
      imagenUrl: imagenUrl || undefined,
      descripcion:
        this.editProdDescripcion.trim() || undefined
    };

    this.isSavingProduct = true;

    this.ordersService.updateProduct(
      prod.id,
      payload
    ).pipe(
      takeUntil(this.sessionEnded$),
      finalize(() => {
        this.isSavingProduct = false;
        this.cdr.markForCheck();
      })
    ).subscribe({

      next: () => {
        if (!this.hasCurrentSession()) return;

        this.logSessionEvent(
          'ProductUpdated',
          `Producto #${prod.id} (${payload.nombre}) actualizado en Neon DB`
        );

        this.editingProductId = null;
        this.editProdErrorMessage = '';

        this.notifySuccess('Producto actualizado', 'Los cambios del producto fueron guardados correctamente.');

        this.loadProducts();
      },

      error: (err) => {
        if (!this.hasCurrentSession()) return;

        console.error(
          'Error al actualizar producto en Neon DB:',
          err
        );

        this.editProdErrorMessage =
          'No se pudo actualizar el producto en Neon PostgreSQL.';

        this.openAlertModal(
          'Error al Guardar',
          this.editProdErrorMessage
        );

        this.cdr.markForCheck();
      }

    });
  }

  deleteProduct(id: number): void {

    if (!this.isAdmin || this.isMutationBusy) return;

    const prod = this.products.find(p => p.id === id);

    if (!prod) return;

    const hasActiveOrders = () => this.orders.some(
      o =>
        Number(o.productoId) === Number(id) &&
        !['ENTREGADO', 'CANCELADO'].includes(
          (o.estado || '').toUpperCase()
        )
    );

    if (hasActiveOrders()) {

      this.openAlertModal(
        'Accion bloqueada',
        `No se puede eliminar "${prod.nombre}" porque tiene pedidos en curso.`
      );

      return;
    }

    this.openConfirmModal(
      'Confirmar eliminacion',
      `¿Esta seguro de eliminar "${prod.nombre}" de Neon PostgreSQL?`,

      () => {

        if (
          !this.isAdmin ||
          this.isMutationBusy ||
          !this.products.some(item => item.id === id)
        ) {
          return;
        }

        if (hasActiveOrders()) {

          this.openAlertModal(
            'Accion bloqueada',
            'El producto tiene pedidos en curso.'
          );

          return;
        }

        void this.runMutation('product', async () => {

          try {

            await firstValueFrom(
              this.ordersService.deleteProduct(id)
            );

            if (!this.hasCurrentSession()) return;

            this.products = this.products.filter(
              item => item.id !== id
            );

            this.logSessionEvent(
              'ProductDeleted',
              `Producto #${id} (${prod.nombre}) eliminado del catalogo`
            );

            this.notifySuccess('Producto eliminado', 'El producto fue eliminado del catalogo correctamente.');

            this.loadProducts();

          } catch (err) {

            console.error('Error al eliminar producto:', err);

            this.openAlertModal(
              'Error',
              `No se pudo confirmar la eliminacion de "${prod.nombre}".`
            );

          }
        });
      }
    );
  }

  get validOrders(): ExtendedOrder[] {
    return getValidOrders(this.orders);
  }

  getTotalSales(): number {
    return sumOrderAmounts(this.validOrders);
  }

  getActiveOrdersCount(): number {
    return countActiveOrders(this.orders);
  }

  getCompletedOrdersCount(): number {
    return countCompletedOrders(this.orders);
  }

  getAverageTicket(): number {
    return averageOrderAmount(this.validOrders);
  }

  get unifiedAuditLogs(): AuditLog[] {
    return mergeOrderAuditLogs(
      this.orders,
      this.sessionAuditLogs,
      order => this.getOrderSummaryLabel(order)
    );
  }

  login(): void {

    if (
      this.sessionInvalidated &&
      isPlatformBrowser(this.platformId)
    ) {
      window.location.reload();
      return;
    }

    if (!isPlatformBrowser(this.platformId)) return;

    if (!this.authReady) {

      this.notifyError(
        'Autenticacion no disponible',
        'Espera a que Microsoft termine de inicializarse. Si el problema continua, recarga la pagina.'
      );

      return;
    }

    const handleLoginError = (err: unknown): void => {

      console.error(
        'Error al iniciar sesion con Microsoft:',
        err
      );

      this.notifyError(
        'Error al iniciar sesion',
        'No fue posible iniciar sesion con Microsoft. Verifica tu conexion y vuelve a intentarlo.'
      );

      this.cdr.markForCheck();
    };

    try {

      const accounts =
        this.msalService.instance.getAllAccounts();

      const request =
        !this.msalService.instance.getActiveAccount() &&
        accounts.length > 1
          ? {
              ...loginRequest,
              prompt: 'select_account'
            }
          : loginRequest;

      this.msalService.loginRedirect(request).subscribe({
        error: handleLoginError
      });

    } catch (err) {

      handleLoginError(err);

    }
  }

  logout(): void {

    if (!isPlatformBrowser(this.platformId)) return;

    const handleLogoutError = (err: unknown): void => {

      console.error(
        'Error al cerrar sesion con Microsoft:',
        err
      );

      this.notifyError(
        'Error al cerrar sesion',
        'No se pudo confirmar el cierre de sesion. Vuelve a intentarlo.'
      );

      this.cdr.markForCheck();
    };

    try {

      this.toastService.cerrar();

      this.msalService.logoutRedirect().subscribe({
        next: () => this.invalidateSession(),
        error: handleLogoutError
      });

    } catch (err) {

      handleLogoutError(err);

    }
  }
}
