import { describe, expect, it } from 'vitest';

import type { ExtendedOrder } from '../models/order.model';

import {
  listCompanies,
  filterOrders,
  getValidOrders,
  sumOrderAmounts,
  countActiveOrders,
  countCompletedOrders,
  averageOrderAmount,
  mergeOrderAuditLogs
} from './order-view.util';

import type { AuditLog } from './order-view.util';

describe('Order View Utils', () => {

  const orders: ExtendedOrder[] = [
    {
      id: 1,
      cliente: 'Empresa Alfa',
      monto: 10000,
      estado: 'CREADO'
    },
    {
      id: 2,
      cliente: 'Empresa Beta',
      monto: 20000,
      estado: 'PAGADO'
    },
    {
      id: 3,
      cliente: 'Empresa Alfa',
      monto: 30000,
      estado: 'ENTREGADO'
    },
    {
      id: 4,
      cliente: 'Empresa Gamma',
      monto: 40000,
      estado: 'CANCELADO'
    }
  ];

  it('debe listar empresas sin duplicados y aplicar filtros', () => {

    expect(listCompanies(orders)).toEqual([
      'Empresa Alfa',
      'Empresa Beta',
      'Empresa Gamma'
    ]);

    expect(
      filterOrders(orders, 'ALFA', '', '')
        .map(order => order.id)
    ).toEqual([1, 3]);

    expect(
      filterOrders(
        orders,
        '',
        'Empresa Alfa',
        'ENTREGADO'
      ).map(order => order.id)
    ).toEqual([3]);
  });

  it('debe calcular los indicadores excluyendo pedidos cancelados del monto', () => {

    const valid = getValidOrders(orders);

    expect(valid.length).toBe(3);

    expect(sumOrderAmounts(valid)).toBe(60000);

    expect(countActiveOrders(orders)).toBe(2);

    expect(countCompletedOrders(orders)).toBe(2);
  });

  it('debe calcular el ticket promedio y manejar listas vacias', () => {

    expect(
      averageOrderAmount(getValidOrders(orders))
    ).toBe(20000);

    expect(averageOrderAmount([])).toBe(0);

    expect(sumOrderAmounts([])).toBe(0);

    expect(countActiveOrders([])).toBe(0);

    expect(countCompletedOrders([])).toBe(0);
  });

  it('debe combinar los registros de sesion con los pedidos', () => {

    const sessionLogs: AuditLog[] = [{
      id: 'session-test',
      evento: 'OrderCreated',
      usuario: 'Administrador',
      timestamp: 'Fecha de prueba',
      detalle: 'Pedido registrado',
      origen: 'SESION'
    }];

    const result = mergeOrderAuditLogs(
      orders,
      sessionLogs,
      () => 'Detalle de prueba'
    );

    expect(result.length).toBe(5);

    expect(result[0].origen).toBe('SESION');

    expect(result[1].origen).toBe('DB');

    expect(result[1].id).toBe('db-order-1');

    expect(result[1].detalle)
      .toContain('Detalle de prueba');
  });

});
