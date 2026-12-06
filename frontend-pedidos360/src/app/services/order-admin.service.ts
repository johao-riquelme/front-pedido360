import { Injectable, inject } from '@angular/core';
import type { ChangeDetectorRef } from '@angular/core';
import { firstValueFrom } from 'rxjs';
import type { Observable } from 'rxjs';
import { finalize, takeUntil } from 'rxjs/operators';

import { OrdersService } from './orders.service';
import type { Product } from '../models/product.model';
import type {
  ExtendedOrder,
  OrderStatus
} from '../models/order.model';

import {
  calculateOrderTotal,
  validateOrderSelection
} from '../utils/form-validation.util';

export interface OrderAdminState {

  readonly isAdmin: boolean;
  readonly canManageOrders: boolean;
  readonly isMutationBusy: boolean;

  isSavingOrder: boolean;

  orders: ExtendedOrder[];
  products: Product[];

  newCliente: string;
  selectedProductId: number | null;
  selectedCantidad: number;
  newMonto: number | null;
  showCreateForm: boolean;
  errorMessage: string;

  editingOrderId: number | null;
  editCliente: string;
  editProductId: number | null;
  editCantidad: number;
  editMonto: number;
  editErrorMessage: string;
  editOrderItemsAllowed: boolean;

  canAdvanceOrder(order: ExtendedOrder): boolean;
  recalculateEditMonto(): void;

  loadOrders(): void;
  loadProducts(): void;

  openAlertModal(
    title: string,
    message: string
  ): void;

  openConfirmModal(
    title: string,
    message: string,
    action: () => void
  ): void;
}

export interface OrderAdminContext {

  state: OrderAdminState;

  cdr: Pick<ChangeDetectorRef, 'markForCheck'>;

  sessionEnded$: Observable<void>;

  editingOrderSnapshot: ExtendedOrder | null;

  hasCurrentSession(): boolean;

  canEditOrderItems(order: ExtendedOrder): boolean;

  logSessionEvent(
    evento: string,
    detalle: string
  ): void;

  notifySuccess(
    titulo: string,
    mensaje: string
  ): void;

  runMutation(
    type: 'order' | 'product',
    action: () => Promise<void>
  ): Promise<void>;
}

@Injectable({
  providedIn: 'root'
})
export class OrderAdminService {

  private readonly ordersService = inject(OrdersService);

  toggleCreateForm(context: OrderAdminContext): void {
    const state = context.state;

    if (!state.isAdmin || state.isMutationBusy) return;
    state.showCreateForm = !state.showCreateForm;
    state.errorMessage = '';
  }

  onProductSelect(context: OrderAdminContext): void {
    const state = context.state;

    const prod = state.products.find(
      p => p.id === state.selectedProductId
    );

    state.newMonto = calculateOrderTotal(
      prod,
      state.selectedCantidad
    );
  }

  createOrder(context: OrderAdminContext): void {
    const state = context.state;


    if (!state.isAdmin || state.isMutationBusy) return;

    state.errorMessage = '';

    if (!state.newCliente.trim()) {
      state.errorMessage =
        'Debe ingresar el nombre de la empresa o cliente.';
      return;
    }

    const prod = state.products.find(
      p => p.id === state.selectedProductId
    );

    if (!prod) {
      state.errorMessage =
        'Debe seleccionar un producto existente del catalogo.';
      return;
    }

    const validation = validateOrderSelection(
      prod,
      state.selectedCantidad
    );

    if (validation.ok === false) {
      state.errorMessage = validation.error;
      return;
    }

    const calculatedMonto = validation.total;

    const newOrderPayload: ExtendedOrder = {
      cliente: state.newCliente.trim(),
      monto: calculatedMonto,
      estado: 'CREADO',
      fecha: new Date().toISOString().split('T')[0],
      productoId: prod.id,
      productoNombre: prod.nombre,
      cantidad: state.selectedCantidad,
      detalleProductos:
        `${prod.nombre} (x${state.selectedCantidad})`
    };

    state.isSavingOrder = true;

    this.ordersService.createOrder(newOrderPayload).pipe(
      takeUntil(context.sessionEnded$),
      finalize(() => {
        state.isSavingOrder = false;
        context.cdr.markForCheck();
      })
    ).subscribe({

      next: (createdOrder) => {
        if (!context.hasCurrentSession()) return;

        context.logSessionEvent(
          'OrderCreated',
          `Pedido #${createdOrder.id} creado para ${createdOrder.cliente} por $${calculatedMonto.toLocaleString('es-CL')}`
        );

        state.newCliente = '';
        state.selectedProductId = null;
        state.selectedCantidad = 1;
        state.newMonto = null;
        state.showCreateForm = false;

        context.notifySuccess('Pedido creado', 'El pedido fue registrado correctamente.');

        state.loadOrders();
      },

      error: (err) => {
        if (!context.hasCurrentSession()) return;
        state.errorMessage =
          'No se pudo confirmar el registro del pedido. Sincroniza antes de volver a intentarlo.';

        console.error(err);
        context.cdr.markForCheck();
      }

    });
  }

  canAdvanceOrder(context: OrderAdminContext, order: ExtendedOrder): boolean {
    const state = context.state;

    if (!state.canManageOrders) return false;
    const current = (order.estado || '').toUpperCase();
    // Aceptar un pedido aún modifica stock desde Angular.
    // Hasta trasladar esa operación al backend, solo Admin puede aceptarlo.
    if (current === 'CREADO' && !state.isAdmin) return false;
    return ['CREADO', 'PAGADO', 'ACEPTADO', 'EN_PREPARACIÓN', 'DESPACHADO'].includes(current);
  }

  advanceStatus(context: OrderAdminContext, order: ExtendedOrder): void {
    const state = context.state;


    if (
      state.isMutationBusy ||
      !state.canAdvanceOrder(order) ||
      !order.id
    ) {
      return;
    }

    const id = order.id;

    const currentOrder = state.orders.find(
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

    void context.runMutation('order', async () => {

      let stockSyncFailed = false;

      try {

        await firstValueFrom(
          this.ordersService.updateStatus(id, nextState)
        );

        if (!context.hasCurrentSession()) return;

      } catch (err) {

        console.error('Error al actualizar estado:', err);

        state.openAlertModal(
          'Error de sincronizacion',
          `No se pudo confirmar el estado del Pedido #${id}. Sincronice antes de reintentar.`
        );

        return;
      }

      // Actualizar la vista despues de la respuesta del backend.

      state.orders = state.orders.map(item =>
        item.id === id
          ? { ...item, estado: nextState }
          : item
      );

      context.logSessionEvent(
        `Order${nextState}`,
        `Pedido #${id} (${currentOrder.cliente}) cambio de ${current} a ${nextState}`
      );

      // Conservar temporalmente la logica existente de stock.
      // Debe confirmarse posteriormente con el backend.

      if (
        nextState === 'ACEPTADO' &&
        currentOrder.productoId
      ) {

        const prod = state.products.find(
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

            if (!context.hasCurrentSession()) return;

            state.products = state.products.map(item =>
              item.id === prod.id
                ? { ...item, stock: updatedStock }
                : item
            );

          } catch (err) {

            stockSyncFailed = true;

            console.error('Error al sincronizar stock:', err);

            state.openAlertModal(
              'Actualizacion parcial',
              `El Pedido #${id} cambio de estado, pero no se pudo confirmar el stock. Revise el inventario antes de continuar.`
            );

          }

          state.loadProducts();

        }
      }

      if (!stockSyncFailed) { context.notifySuccess('Estado actualizado', 'El estado del pedido fue actualizado correctamente.'); }

      state.loadOrders();

    });
  }

  cancelOrder(context: OrderAdminContext, order: ExtendedOrder): void {
    const state = context.state;


    if (
      !state.isAdmin ||
      state.isMutationBusy ||
      !order.id
    ) {
      return;
    }

    const id = order.id;

    const currentOrder = state.orders.find(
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

    void context.runMutation('order', async () => {

      try {

        await firstValueFrom(
          this.ordersService.updateStatus(id, 'CANCELADO')
        );

        if (!context.hasCurrentSession()) return;

        state.orders = state.orders.map(item =>
          item.id === id
            ? { ...item, estado: 'CANCELADO' }
            : item
        );

        context.logSessionEvent(
          'OrderCancelled',
          `Pedido #${id} (${currentOrder.cliente}) fue cancelado`
        );

        context.notifySuccess('Pedido cancelado', 'El pedido fue cancelado correctamente.');

        state.loadOrders();

      } catch (err) {

        console.error('Error al cancelar pedido:', err);

        state.openAlertModal(
          'Error',
          `No se pudo confirmar la cancelacion del Pedido #${id}.`
        );

      }
    });
  }

  deleteOrder(context: OrderAdminContext, id?: number): void {
    const state = context.state;


    if (
      !state.isAdmin ||
      state.isMutationBusy ||
      !id ||
      !state.orders.some(item => item.id === id)
    ) {
      return;
    }

    const orderId = id;

    state.openConfirmModal(
      'Confirmar eliminacion',
      `¿Esta seguro de eliminar permanentemente el Pedido #${orderId} de la base de datos?`,

      () => {

        if (
          !state.isAdmin ||
          state.isMutationBusy ||
          !state.orders.some(item => item.id === orderId)
        ) {
          return;
        }

        void context.runMutation('order', async () => {

          try {

            await firstValueFrom(
              this.ordersService.deleteOrder(orderId)
            );

            if (!context.hasCurrentSession()) return;

            state.orders = state.orders.filter(
              item => item.id !== orderId
            );

            context.logSessionEvent(
              'OrderDeleted',
              `Pedido #${orderId} eliminado de Neon DB`
            );

            context.notifySuccess('Pedido eliminado', 'El pedido fue eliminado correctamente.');

            state.loadOrders();

          } catch (err) {

            console.error('Error al eliminar pedido:', err);

            state.openAlertModal(
              'Error',
              `No se pudo confirmar la eliminacion del Pedido #${orderId}.`
            );

          }
        });
      }
    );
  }

  canEditOrderItems(context: OrderAdminContext, order: ExtendedOrder): boolean {
    const state = context.state;


    if ((order.estado || '').toUpperCase() !== 'CREADO') {
      return false;
    }

    if (!state.products.some(p => p.id === order.productoId)) {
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
      state.products.find(
        p => p.id === order.productoId
      )?.nombre;

    return !detail ||
      detail === `${name} (x${order.cantidad})`;
  }

  startEdit(context: OrderAdminContext, order: ExtendedOrder): void {
    const state = context.state;


    if (
      !state.isAdmin ||
      state.isMutationBusy ||
      !order.id
    ) {
      return;
    }

    state.editingOrderId = order.id;

    context.editingOrderSnapshot = { ...order };

    state.editOrderItemsAllowed =
      context.canEditOrderItems(order);

    state.editCliente = order.cliente;
    state.editProductId = order.productoId ?? null;
    state.editCantidad = order.cantidad ?? 1;
    state.editMonto = order.monto ?? order.total ?? 0;
    state.editErrorMessage = '';
  }

  onEditProductOrCantidadChange(context: OrderAdminContext): void {
    const state = context.state;

    state.editErrorMessage = '';
    state.recalculateEditMonto();
  }

  recalculateEditMonto(context: OrderAdminContext): void {
    const state = context.state;


    const original = context.editingOrderSnapshot;

    if (!original) return;

    if (
      !state.editOrderItemsAllowed ||
      (
        state.editProductId === (original.productoId ?? null) &&
        state.editCantidad === (original.cantidad ?? 1)
      )
    ) {
      state.editMonto =
        original.monto ?? original.total ?? 0;

      return;
    }

    const prod = state.products.find(
      p => p.id === state.editProductId
    );

    state.editMonto = calculateOrderTotal(
      prod,
      state.editCantidad
    ) ?? 0;
  }

  cancelEdit(context: OrderAdminContext): void {
    const state = context.state;


    if (state.isMutationBusy) return;

    state.editingOrderId = null;
    context.editingOrderSnapshot = null;
    state.editOrderItemsAllowed = false;
    state.editErrorMessage = '';
  }

  saveEdit(context: OrderAdminContext, order: ExtendedOrder): void {
    const state = context.state;


    if (
      !state.isAdmin ||
      state.isMutationBusy ||
      !order.id ||
      state.editingOrderId !== order.id ||
      !context.editingOrderSnapshot
    ) {
      return;
    }

    state.editErrorMessage = '';

    if (!state.editCliente.trim()) {
      state.editErrorMessage =
        'Debe ingresar una empresa o cliente valido.';
      return;
    }

    const original = context.editingOrderSnapshot;

    const itemsChanged =
      state.editProductId !== (original.productoId ?? null) ||
      state.editCantidad !== (original.cantidad ?? 1);

    const updatedOrder: ExtendedOrder = {
      ...order,
      cliente: state.editCliente.trim()
    };

    if (itemsChanged) {

      if (
        !state.editOrderItemsAllowed ||
        !context.canEditOrderItems(order)
      ) {
        state.editErrorMessage =
          'Este pedido conserva sus productos, cantidades y monto originales.';

        return;
      }

      const prod = state.products.find(
        p => p.id === state.editProductId
      );

      if (!prod) {
        state.editErrorMessage =
          'Debe seleccionar un producto existente del catalogo.';
        return;
      }

      const validation = validateOrderSelection(
        prod,
        state.editCantidad
      );

      if (validation.ok === false) {
        state.editErrorMessage = validation.error;
        return;
      }

      Object.assign(updatedOrder, {
        productoId: prod.id,
        productoNombre: prod.nombre,
        cantidad: state.editCantidad,
        monto: validation.total,
        total: validation.total,
        detalleProductos:
          `${prod.nombre} (x${state.editCantidad})`
      });
    }

    state.isSavingOrder = true;

    this.ordersService.updateOrder(
      order.id,
      updatedOrder
    ).pipe(

      takeUntil(context.sessionEnded$),
      finalize(() => {
        state.isSavingOrder = false;
        context.cdr.markForCheck();
      })

    ).subscribe({

      next: () => {
        if (!context.hasCurrentSession()) return;

        context.logSessionEvent(
          'OrderUpdated',
          `Pedido #${order.id} actualizado (${updatedOrder.cliente})`
        );

        state.editingOrderId = null;
        context.editingOrderSnapshot = null;
        state.editOrderItemsAllowed = false;

        context.notifySuccess('Pedido actualizado', 'Los cambios del pedido fueron guardados correctamente.');

        state.loadOrders();
        state.loadProducts();
      },

      error: (err) => {
        if (!context.hasCurrentSession()) return;

        console.error(
          'Error al actualizar pedido:',
          err
        );

        state.editErrorMessage =
          'No se pudo confirmar la actualizacion. Verifica la conexion y sincroniza antes de reintentar.';

        state.openAlertModal(
          'Error al guardar',
          state.editErrorMessage
        );

        context.cdr.markForCheck();
      }

    });
  }
}
