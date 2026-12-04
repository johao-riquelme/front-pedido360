import { Injectable, inject } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { Observable } from 'rxjs';
import { map } from 'rxjs/operators';
import { Order, OrderStatus } from '../models/order.model';
import { Product } from '../models/product.model';
@Injectable({
  providedIn: 'root'
})
export class OrdersService {
  private readonly http = inject(HttpClient);
  private readonly apiUrl = '/api/orders';
  private readonly productsUrl = '/api/products';
  private normalizeOrder(order: Order): Order {
    return {
      ...order,
      monto: order.monto ?? order.total ?? 0
    };
  }
  getOrders(): Observable<Order[]> {
    return this.http.get<Order[]>(this.apiUrl).pipe(
      map(orders =>
        orders.map(order => this.normalizeOrder(order))
      )
    );
  }
  createOrder(order: Order): Observable<Order> {
    const payload = {
      ...order,
      total: order.monto ?? order.total ?? 0
    };
    return this.http.post<Order>(
      this.apiUrl,
      payload
    );
  }
  updateOrder(
    id: number,
    order: Partial<Order>
  ): Observable<Order> {
    const payload: Partial<Order> = {
      ...order
    };
    const total = order.monto ?? order.total;
    if (total !== undefined && total !== null) {
      payload.total = total;
    }
    return this.http.put<Order>(
      `${this.apiUrl}/${id}`,
      payload
    );
  }
  updateStatus(
    id: number,
    estado: OrderStatus
  ): Observable<any> {
    return this.http.put(
      `${this.apiUrl}/${id}/status`,
      { estado }
    );
  }
  deleteOrder(id: number): Observable<any> {

    return this.http.delete(
      `${this.apiUrl}/${id}`
    );
  }
  getProducts(): Observable<Product[]> {

    return this.http.get<Product[]>(
      this.productsUrl
    );
  }
  createProduct(
    product: Partial<Product>
  ): Observable<Product> {
    return this.http.post<Product>(
      this.productsUrl,
      product
    );
  }
  updateProduct(
    id: number,
    product: Partial<Product>
  ): Observable<Product> {
    return this.http.put<Product>(
      `${this.productsUrl}/${id}`,
      product
    );
  }
  deleteProduct(id: number): Observable<any> {
    return this.http.delete(
      `${this.productsUrl}/${id}`
    );
  }
}