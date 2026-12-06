import { describe, expect, it } from 'vitest';

import type { Product } from '../models/product.model';

import {
  calculateCartTotal,
  countCartItems,
  validateCheckoutCart
} from './cart-checkout.util';

describe('Cart Checkout Utils', () => {

  const mouse: Product = {
    id: 1,
    nombre: 'Mouse',
    categoria: 'Tecnologia',
    precio: 5000,
    stock: 10
  };

  const teclado: Product = {
    id: 2,
    nombre: 'Teclado',
    categoria: 'Tecnologia',
    precio: 15000,
    stock: 5
  };

  it('debe calcular el monto y las unidades del carrito', () => {

    const cart = [
      { product: mouse, quantity: 2 },
      { product: teclado, quantity: 1 }
    ];

    expect(calculateCartTotal(cart)).toBe(25000);

    expect(countCartItems(cart)).toBe(3);

    expect(calculateCartTotal([])).toBe(0);

    expect(countCartItems([])).toBe(0);
  });

  it('debe validar un carrito con productos disponibles', () => {

    const result = validateCheckoutCart(
      [{ product: mouse, quantity: 2 }],
      [mouse, teclado]
    );

    expect(result.issues).toEqual([]);

    expect(result.priceChanged).toBe(false);

    expect(result.total).toBe(10000);

    expect(result.updated.length).toBe(1);
  });

  it('debe detectar cambios de precio antes del pago', () => {

    const updatedMouse = {
      ...mouse,
      precio: 6000
    };

    const result = validateCheckoutCart(
      [{ product: mouse, quantity: 2 }],
      [updatedMouse]
    );

    expect(result.priceChanged).toBe(true);

    expect(result.total).toBe(12000);

    expect(result.updated[0].product.precio).toBe(6000);

    expect(mouse.precio).toBe(5000);
  });

  it('debe detectar stock insuficiente', () => {

    const result = validateCheckoutCart(
      [{ product: mouse, quantity: 11 }],
      [mouse]
    );

    expect(result.issues.length).toBeGreaterThan(0);

    expect(result.issues.join(' '))
      .toContain('10 unidades disponibles');
  });

  it('debe detectar productos duplicados en el carrito', () => {

    const result = validateCheckoutCart(
      [
        { product: mouse, quantity: 1 },
        { product: mouse, quantity: 2 }
      ],
      [mouse]
    );

    expect(result.issues.length).toBeGreaterThan(0);

    expect(result.issues.join(' '))
      .toContain('repetidos');
  });

  it('debe detectar productos que ya no estan disponibles', () => {

    const result = validateCheckoutCart(
      [{ product: mouse, quantity: 1 }],
      [teclado]
    );

    expect(result.issues.length).toBeGreaterThan(0);

    expect(result.issues.join(' '))
      .toContain('ya no');

    expect(result.updated.length).toBe(1);
  });

  it('debe detectar cantidades precios y stock invalidos', () => {

    for (const quantity of [0, -1, 1.5, NaN]) {

      const result = validateCheckoutCart(
        [{ product: mouse, quantity }],
        [mouse]
      );

      expect(result.issues.length).toBeGreaterThan(0);
    }

    const invalidPrice = validateCheckoutCart(
      [{ product: mouse, quantity: 1 }],
      [{ ...mouse, precio: -1000 }]
    );

    expect(invalidPrice.issues.length)
      .toBeGreaterThan(0);

    const invalidStock = validateCheckoutCart(
      [{ product: mouse, quantity: 1 }],
      [{ ...mouse, stock: -5 }]
    );

    expect(invalidStock.issues.length)
      .toBeGreaterThan(0);
  });

});
