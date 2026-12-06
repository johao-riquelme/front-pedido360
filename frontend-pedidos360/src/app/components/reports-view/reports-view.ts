import { Component, Input, Output, EventEmitter } from '@angular/core';
import { CommonModule } from '@angular/common';

import type { Order } from '../../models/order.model';

import {
  type AuditLog,
  getValidOrders,
  sumOrderAmounts,
  countActiveOrders,
  countCompletedOrders,
  averageOrderAmount,
  mergeOrderAuditLogs
} from '../../utils/order-view.util';

import { MessagingDashboardComponent } from
  '../messaging-dashboard/messaging-dashboard';

@Component({
  selector: 'section[appReportsView]',
  standalone: true,
  imports: [CommonModule, MessagingDashboardComponent],
  templateUrl: './reports-view.html',
  styleUrl: './reports-view.css'
})
export class ReportsViewComponent {

  @Input({ required: true }) orders: Order[] = [];

  @Input({ required: true }) sessionAuditLogs: AuditLog[] = [];

  @Input({ required: true }) orderSummary!: (order: Order) => string;

  @Output() refresh = new EventEmitter<void>();

  get validOrders(): Order[] {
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
      order => this.orderSummary(order)
    );
  }
}
