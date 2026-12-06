import { Injectable, inject } from '@angular/core';
import type { ChangeDetectorRef } from '@angular/core';
import { firstValueFrom } from 'rxjs';
import type { Observable } from 'rxjs';
import { finalize, takeUntil } from 'rxjs/operators';

import { OrdersService } from './orders.service';
import type { Product } from '../models/product.model';
import type { ExtendedOrder } from '../models/order.model';
import { validateProductForm } from '../utils/form-validation.util';

export interface ProductAdminState {
  readonly isAdmin: boolean;
  readonly isMutationBusy: boolean;

  products: Product[];
  orders: ExtendedOrder[];

  showProdForm: boolean;
  prodErrorMessage: string;
  isSavingProduct: boolean;

  newProdNombre: string;
  newProdCategoria: string;
  newProdPrecio: number | null;
  newProdStock: number | null;
  newProdImagenUrl: string;
  newProdDescripcion: string;

  editingProductId: number | null;
  editProdNombre: string;
  editProdCategoria: string;
  editProdPrecio: number | null;
  editProdStock: number | null;
  editProdImagenUrl: string;
  editProdDescripcion: string;
  editProdErrorMessage: string;

  loadProducts(): void;

  openAlertModal(title: string, message: string): void;

  openConfirmModal(
    title: string,
    message: string,
    action: () => void
  ): void;
}

export interface ProductAdminContext {
  state: ProductAdminState;
  cdr: Pick<ChangeDetectorRef, 'markForCheck'>;
  sessionEnded$: Observable<void>;

  hasCurrentSession(): boolean;

  logSessionEvent(evento: string, detalle: string): void;

  notifySuccess(titulo: string, mensaje: string): void;

  runMutation(
    type: 'order' | 'product',
    action: () => Promise<void>
  ): Promise<void>;
}

@Injectable({
  providedIn: 'root'
})
export class ProductAdminService {

  private readonly ordersService = inject(OrdersService);

  toggleProdForm(context: ProductAdminContext): void {
    const state = context.state;

    if (!state.isAdmin || state.isMutationBusy) return;
    state.showProdForm = !state.showProdForm;
    state.prodErrorMessage = '';
  }

  createProduct(context: ProductAdminContext): void {
    const state = context.state;


    if (!state.isAdmin || state.isMutationBusy) return;

    state.prodErrorMessage = '';

    const validation = validateProductForm({
      nombre: state.newProdNombre,
      precio: state.newProdPrecio,
      stock: state.newProdStock,
      imagenUrl: state.newProdImagenUrl
    });

    if (validation) {
      state.prodErrorMessage = validation;
      return;
    }

    const imagenUrl = state.newProdImagenUrl.trim();

    const payload: Partial<Product> = {
      nombre: state.newProdNombre.trim(),
      categoria: state.newProdCategoria.trim() || 'General',
      precio: Number(state.newProdPrecio),
      stock: Number(state.newProdStock),
      imagenUrl: imagenUrl || undefined,
      descripcion:
        state.newProdDescripcion.trim() || undefined
    };

    state.isSavingProduct = true;

    this.ordersService.createProduct(payload).pipe(
      takeUntil(context.sessionEnded$),
      finalize(() => {
        state.isSavingProduct = false;
        context.cdr.markForCheck();
      })
    ).subscribe({

      next: (created) => {
        if (!context.hasCurrentSession()) return;

        context.logSessionEvent(
          'ProductCreated',
          `Producto "${created.nombre}" agregado al catalogo de Neon DB`
        );

        state.newProdNombre = '';
        state.newProdCategoria = '';
        state.newProdPrecio = null;
        state.newProdStock = null;
        state.newProdImagenUrl = '';
        state.newProdDescripcion = '';

        state.showProdForm = false;

        context.notifySuccess('Producto creado', 'El producto fue agregado al catalogo correctamente.');

        state.loadProducts();
      },

      error: (err) => {
        if (!context.hasCurrentSession()) return;

        state.prodErrorMessage =
          'No se pudo confirmar el registro del producto. Sincroniza antes de volver a intentarlo.';

        console.error(err);
        context.cdr.markForCheck();
      }

    });
  }

  startEditProduct(context: ProductAdminContext, prod: Product): void {
    const state = context.state;


    if (!state.isAdmin || state.isMutationBusy) return;

    state.editingProductId = prod.id;
    state.editProdErrorMessage = '';

    state.editProdNombre = prod.nombre;
    state.editProdCategoria = prod.categoria || '';
    state.editProdPrecio = prod.precio;
    state.editProdStock = prod.stock;
    state.editProdImagenUrl = prod.imagenUrl || '';
    state.editProdDescripcion = prod.descripcion || '';
  }

  cancelEditProduct(context: ProductAdminContext): void {
    const state = context.state;


    if (state.isMutationBusy) return;

    state.editingProductId = null;
    state.editProdErrorMessage = '';
  }

  saveEditProduct(context: ProductAdminContext, prod: Product): void {
    const state = context.state;


    if (
      !state.isAdmin ||
      state.isMutationBusy ||
      state.editingProductId !== prod.id
    ) {
      return;
    }

    state.editProdErrorMessage = '';

    const validation = validateProductForm({
      nombre: state.editProdNombre,
      precio: state.editProdPrecio,
      stock: state.editProdStock,
      imagenUrl: state.editProdImagenUrl
    });

    if (validation) {
      state.editProdErrorMessage = validation;
      return;
    }

    const imagenUrl = state.editProdImagenUrl.trim();

    const payload: Partial<Product> = {
      id: prod.id,
      nombre: state.editProdNombre.trim(),
      categoria: state.editProdCategoria.trim() || 'General',
      precio: Number(state.editProdPrecio),
      stock: Number(state.editProdStock),
      imagenUrl: imagenUrl || undefined,
      descripcion:
        state.editProdDescripcion.trim() || undefined
    };

    state.isSavingProduct = true;

    this.ordersService.updateProduct(
      prod.id,
      payload
    ).pipe(
      takeUntil(context.sessionEnded$),
      finalize(() => {
        state.isSavingProduct = false;
        context.cdr.markForCheck();
      })
    ).subscribe({

      next: () => {
        if (!context.hasCurrentSession()) return;

        context.logSessionEvent(
          'ProductUpdated',
          `Producto #${prod.id} (${payload.nombre}) actualizado en Neon DB`
        );

        state.editingProductId = null;
        state.editProdErrorMessage = '';

        context.notifySuccess('Producto actualizado', 'Los cambios del producto fueron guardados correctamente.');

        state.loadProducts();
      },

      error: (err) => {
        if (!context.hasCurrentSession()) return;

        console.error(
          'Error al actualizar producto en Neon DB:',
          err
        );

        state.editProdErrorMessage =
          'No se pudo actualizar el producto en Neon PostgreSQL.';

        state.openAlertModal(
          'Error al Guardar',
          state.editProdErrorMessage
        );

        context.cdr.markForCheck();
      }

    });
  }

  deleteProduct(context: ProductAdminContext, id: number): void {
    const state = context.state;


    if (!state.isAdmin || state.isMutationBusy) return;

    const prod = state.products.find(p => p.id === id);

    if (!prod) return;

    const hasActiveOrders = () => state.orders.some(
      o =>
        Number(o.productoId) === Number(id) &&
        !['ENTREGADO', 'CANCELADO'].includes(
          (o.estado || '').toUpperCase()
        )
    );

    if (hasActiveOrders()) {

      state.openAlertModal(
        'Accion bloqueada',
        `No se puede eliminar "${prod.nombre}" porque tiene pedidos en curso.`
      );

      return;
    }

    state.openConfirmModal(
      'Confirmar eliminacion',
      `¿Esta seguro de eliminar "${prod.nombre}" de Neon PostgreSQL?`,

      () => {

        if (
          !state.isAdmin ||
          state.isMutationBusy ||
          !state.products.some(item => item.id === id)
        ) {
          return;
        }

        if (hasActiveOrders()) {

          state.openAlertModal(
            'Accion bloqueada',
            'El producto tiene pedidos en curso.'
          );

          return;
        }

        void context.runMutation('product', async () => {

          try {

            await firstValueFrom(
              this.ordersService.deleteProduct(id)
            );

            if (!context.hasCurrentSession()) return;

            state.products = state.products.filter(
              item => item.id !== id
            );

            context.logSessionEvent(
              'ProductDeleted',
              `Producto #${id} (${prod.nombre}) eliminado del catalogo`
            );

            context.notifySuccess('Producto eliminado', 'El producto fue eliminado del catalogo correctamente.');

            state.loadProducts();

          } catch (err) {

            console.error('Error al eliminar producto:', err);

            state.openAlertModal(
              'Error',
              `No se pudo confirmar la eliminacion de "${prod.nombre}".`
            );

          }
        });
      }
    );
  }
}
