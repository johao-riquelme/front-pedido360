import type { ExtendedOrder } from '../models/order.model';

export interface AuditLog {
  id: string;
  evento: string;
  usuario: string;
  timestamp: string;
  detalle: string;
  origen: 'DB' | 'SESION';
}

export function listCompanies(
  orders: readonly ExtendedOrder[]
): string[] {

  const names = orders
    .map(order => (order.cliente || '').trim())
    .filter(name => name.length > 0);

  return Array.from(new Set(names))
    .sort((a, b) => a.localeCompare(b, 'es'));
}

export function filterOrders(
  orders: readonly ExtendedOrder[],
  companySearch: string,
  companyFilter: string,
  statusFilter: string
): ExtendedOrder[] {

  const search = companySearch.toLowerCase().trim();
  const selectedCompany = companyFilter.trim();
  const selectedStatus = statusFilter.toUpperCase().trim();

  return orders.filter(order => {

    const cliente = (order.cliente || '').trim();

    const matchesSearch =
      !search || cliente.toLowerCase().includes(search);

    const matchesDropdown =
      !selectedCompany || cliente === selectedCompany;

    const matchesStatus =
      !selectedStatus ||
      (order.estado || '').toUpperCase() === selectedStatus;

    return matchesSearch &&
      matchesDropdown &&
      matchesStatus;
  });
}

export function getValidOrders(
  orders: readonly ExtendedOrder[]
): ExtendedOrder[] {

  return orders.filter(order =>
    (order.estado || '').toUpperCase() !== 'CANCELADO'
  );
}

export function sumOrderAmounts(
  orders: readonly ExtendedOrder[]
): number {

  return orders.reduce(
    (sum, order) => sum + (order.monto || 0),
    0
  );
}

export function countActiveOrders(
  orders: readonly ExtendedOrder[]
): number {

  return orders.filter(order => {

    const status = (order.estado || '').toUpperCase();

    return status !== 'ENTREGADO' &&
      status !== 'CANCELADO';

  }).length;
}

export function countCompletedOrders(
  orders: readonly ExtendedOrder[]
): number {

  return orders.filter(order => {

    const status = (order.estado || '').toUpperCase();

    return status === 'PAGADO' ||
      status === 'ENTREGADO';

  }).length;
}

export function averageOrderAmount(
  orders: readonly ExtendedOrder[]
): number {

  return orders.length > 0
    ? Math.round(sumOrderAmounts(orders) / orders.length)
    : 0;
}

export function mergeOrderAuditLogs(
  orders: readonly ExtendedOrder[],
  sessionLogs: readonly AuditLog[],
  getSummary: (order: ExtendedOrder) => string
): AuditLog[] {

  const dbEvents: AuditLog[] = orders.map(order => {

    const estado =
      (order.estado || 'CREADO').toUpperCase();

    const detalleProd = getSummary(order);

    return {
      id: `db-order-${order.id}`,
      evento: `Order${estado.charAt(0) + estado.slice(1).toLowerCase()}`,
      usuario: order.cliente || 'Cliente Corporativo',
      timestamp: order.fecha || 'Registrado en Neon DB',
      detalle: `Pedido #${order.id} — ${detalleProd} — Monto: $${(order.monto || 0).toLocaleString('es-CL')} (Estado: ${estado})`,
      origen: 'DB'
    };
  });

  return [...sessionLogs, ...dbEvents];
}
