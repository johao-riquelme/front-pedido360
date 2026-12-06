import { OrderAdminService, type OrderAdminContext } from './services/order-admin.service';
import { ProductAdminService, type ProductAdminContext } from './services/product-admin.service';
import { productImage, fallbackProductImage } from './utils/product-view.util';
import { ToastService } from './services/toast.service';
import { Component, OnInit, inject, PLATFORM_ID, ChangeDetectorRef, DestroyRef } from '@angular/core';
import { CommonModule, isPlatformBrowser } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { MsalService, MsalBroadcastService } from '@azure/msal-angular';
import { AccountInfo, InteractionStatus } from '@azure/msal-browser';
import { firstValueFrom, Subject } from 'rxjs';
import { filter, takeUntil } from 'rxjs/operators';
import { takeUntilDestroyed } from '@angular/core/rxjs-interop';
import { loginRequest } from './auth-config';
import { OrdersService } from './services/orders.service';
import { ExtendedOrder, OrderItemDetail } from './models/order.model';
import { Product } from './models/product.model';


import { resolveOrderItems, orderSummary } from './utils/order-items.util';
import { CustomerViewComponent } from './components/customer-view/customer-view';
import { ReportsViewComponent } from './components/reports-view/reports-view';

import {
  listCompanies,
  filterOrders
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
    ReportsViewComponent
  ],
  templateUrl: './app.html',
  styleUrl: './app.css'
})
export class App implements OnInit {
  private msalService = inject(MsalService);
  private msalBroadcastService = inject(MsalBroadcastService);
  private ordersService = inject(OrdersService);
  private readonly orderAdmin = inject(OrderAdminService);
  private readonly productAdmin = inject(ProductAdminService);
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

  readonly reportOrderSummary = (order: ExtendedOrder): string =>
    this.getOrderSummaryLabel(order);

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


  private get orderAdminContext(): OrderAdminContext {
    const app = this;

    return {
      state: this,
      cdr: this.cdr,
      sessionEnded$: this.sessionEnded$,

      get editingOrderSnapshot() {
        return app.editingOrderSnapshot;
      },

      set editingOrderSnapshot(value: ExtendedOrder | null) {
        app.editingOrderSnapshot = value;
      },

      hasCurrentSession: () => this.hasCurrentSession(),
      canEditOrderItems: order => this.canEditOrderItems(order),
      logSessionEvent: (evento, detalle) =>
        this.logSessionEvent(evento, detalle),
      notifySuccess: (titulo, mensaje) =>
        this.notifySuccess(titulo, mensaje),
      runMutation: (type, action) =>
        this.runMutation(type, action)
    };
  }

  toggleCreateForm(): void {
    this.orderAdmin.toggleCreateForm(this.orderAdminContext);
  }

  onProductSelect(): void {
    this.orderAdmin.onProductSelect(this.orderAdminContext);
  }

  createOrder(): void {
    this.orderAdmin.createOrder(this.orderAdminContext);
  }

  canAdvanceOrder(order: ExtendedOrder): boolean {
    return this.orderAdmin.canAdvanceOrder(this.orderAdminContext, order);
  }

  advanceStatus(order: ExtendedOrder): void {
    this.orderAdmin.advanceStatus(this.orderAdminContext, order);
  }

  cancelOrder(order: ExtendedOrder): void {
    this.orderAdmin.cancelOrder(this.orderAdminContext, order);
  }

  deleteOrder(id?: number): void {
    this.orderAdmin.deleteOrder(this.orderAdminContext, id);
  }

  private canEditOrderItems(order: ExtendedOrder): boolean {
    return this.orderAdmin.canEditOrderItems(this.orderAdminContext, order);
  }

  startEdit(order: ExtendedOrder): void {
    this.orderAdmin.startEdit(this.orderAdminContext, order);
  }

  onEditProductOrCantidadChange(): void {
    this.orderAdmin.onEditProductOrCantidadChange(this.orderAdminContext);
  }

  recalculateEditMonto(): void {
    this.orderAdmin.recalculateEditMonto(this.orderAdminContext);
  }

  cancelEdit(): void {
    this.orderAdmin.cancelEdit(this.orderAdminContext);
  }

  saveEdit(order: ExtendedOrder): void {
    this.orderAdmin.saveEdit(this.orderAdminContext, order);
  }


  private get productAdminContext(): ProductAdminContext {
    return {
      state: this,
      cdr: this.cdr,
      sessionEnded$: this.sessionEnded$,
      hasCurrentSession: () => this.hasCurrentSession(),
      logSessionEvent: (evento, detalle) =>
        this.logSessionEvent(evento, detalle),
      notifySuccess: (titulo, mensaje) =>
        this.notifySuccess(titulo, mensaje),
      runMutation: (type, action) =>
        this.runMutation(type, action)
    };
  }

  toggleProdForm(): void {
    this.productAdmin.toggleProdForm(this.productAdminContext);
  }

  createProduct(): void {
    this.productAdmin.createProduct(this.productAdminContext);
  }

  startEditProduct(prod: Product): void {
    this.productAdmin.startEditProduct(this.productAdminContext, prod);
  }

  cancelEditProduct(): void {
    this.productAdmin.cancelEditProduct(this.productAdminContext);
  }

  saveEditProduct(prod: Product): void {
    this.productAdmin.saveEditProduct(this.productAdminContext, prod);
  }

  deleteProduct(id: number): void {
    this.productAdmin.deleteProduct(this.productAdminContext, id);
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
