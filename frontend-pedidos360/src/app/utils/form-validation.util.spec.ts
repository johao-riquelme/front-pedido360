import { describe, expect, it } from 'vitest';

import {
  calculateOrderTotal,
  isValidImageUrl,
  validateOrderSelection,
  validateProductForm
} from './form-validation.util';

describe('Validaciones de formularios', () => {

  const product = {
    nombre: 'Teclado',
    precio: 10000,
    stock: 5
  };

  const valid = {
    ...product,
    imagenUrl: ''
  };

  it('acepta un producto valido con stock cero', () => {
    expect(
      validateProductForm({
        ...valid,
        stock: 0
      })
    ).toBeNull();
  });

  it('rechaza un nombre vacio', () => {
    expect(
      validateProductForm({
        ...valid,
        nombre: '   '
      })
    ).not.toBeNull();
  });

  it('rechaza precios invalidos', () => {
    for (const precio of [
      null, 0, -1, 1.5, NaN, Infinity,
      Number.MAX_SAFE_INTEGER + 1
    ]) {
      expect(
        validateProductForm({
          ...valid,
          precio
        })
      ).not.toBeNull();
    }
  });

  it('rechaza stock invalido', () => {
    for (const stock of [
      null, -1, 1.5, NaN, Infinity
    ]) {
      expect(
        validateProductForm({
          ...valid,
          stock
        })
      ).not.toBeNull();
    }
  });

  it('valida las URLs de imagenes', () => {
    expect(
      isValidImageUrl('https://example.com/image.png')
    ).toBe(true);

    expect(
      isValidImageUrl('http://example.com/image.png')
    ).toBe(true);

    for (const url of [
      'https://',
      'javascript:alert(1)',
      'ftp://example.com/a',
      'https://a:b@example.com/a',
      'https://a b.com/a'
    ]) {
      expect(isValidImageUrl(url)).toBe(false);

      expect(
        validateProductForm({
          ...valid,
          imagenUrl: url
        })
      ).not.toBeNull();
    }
  });

  it('calcula correctamente el monto del pedido', () => {
    expect(
      validateOrderSelection(product, 2)
    ).toEqual({
      ok: true,
      total: 20000
    });

    expect(
      validateOrderSelection(product, 5)
    ).toEqual({
      ok: true,
      total: 50000
    });
  });

  it('rechaza cantidades invalidas o superiores al stock', () => {
    for (const cantidad of [
      null, 0, -1, 1.5, NaN, Infinity, '2', 6
    ]) {
      expect(
        validateOrderSelection(product, cantidad).ok
      ).toBe(false);
    }
  });

  it('rechaza stock o precio invalido del catalogo', () => {
    expect(
      validateOrderSelection({
        ...product,
        stock: NaN
      }, 1).ok
    ).toBe(false);

    expect(
      validateOrderSelection({
        ...product,
        precio: 0
      }, 1).ok
    ).toBe(false);
  });

  it('rechaza montos fuera del rango permitido', () => {
    expect(
      calculateOrderTotal(undefined, 2)
    ).toBeNull();

    expect(
      calculateOrderTotal(product, 0)
    ).toBeNull();

    expect(
      calculateOrderTotal({
        precio: Number.MAX_SAFE_INTEGER
      }, 2)
    ).toBeNull();
  });

});
