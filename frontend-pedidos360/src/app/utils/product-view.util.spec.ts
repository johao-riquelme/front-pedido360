import { describe, expect, it } from 'vitest';

import type { Product } from '../models/product.model';

import {
  productImage,
  fallbackProductImage,
  productDescription,
  listProductCategories,
  filterCatalogProducts
} from './product-view.util';

describe('Product View Utils', () => {

  const products: Product[] = [
    {
      id: 1,
      nombre: 'Mouse',
      categoria: 'Tecnologia',
      precio: 5000,
      stock: 10
    },
    {
      id: 2,
      nombre: 'Teclado',
      categoria: 'Tecnologia',
      precio: 15000,
      stock: 5
    },
    {
      id: 3,
      nombre: 'Silla',
      categoria: 'Oficina',
      precio: 50000,
      stock: 3
    }
  ];

  it('debe conservar las imagenes registradas en el catalogo', () => {

    const product = {
      ...products[0],
      imagenUrl: 'https://example.com/mouse.png'
    };

    expect(productImage(product, 'admin'))
      .toBe(product.imagenUrl);

    expect(productImage(product, 'customer'))
      .toBe(product.imagenUrl);
  });

  it('debe utilizar imagenes de respaldo segun la vista', () => {

    expect(productImage(products[0], 'admin'))
      .toContain('w=400');

    expect(productImage(products[0], 'customer'))
      .toContain('w=800');

    expect(productImage(null, 'admin'))
      .toBe(fallbackProductImage('admin'));

    expect(productImage(null, 'customer'))
      .toBe(fallbackProductImage('customer'));

    expect(productImage({
      ...products[0],
      imagenUrl: 'https://picsum.photos/400'
    }, 'customer')).toContain('images.unsplash.com');
  });

  it('debe conservar las descripciones registradas', () => {

    const product = {
      ...products[0],
      descripcion: 'Descripcion registrada en el catalogo'
    };

    expect(productDescription(product))
      .toBe(product.descripcion);

    expect(productDescription(null).length)
      .toBeGreaterThan(0);
  });

  it('debe listar categorias y filtrar productos', () => {

    expect(listProductCategories(products))
      .toEqual(['Oficina', 'Tecnologia']);

    expect(
      filterCatalogProducts(products, 'MOUSE', '')
        .map(product => product.id)
    ).toEqual([1]);

    expect(
      filterCatalogProducts(products, '', 'Tecnologia')
        .map(product => product.id)
    ).toEqual([1, 2]);

    expect(
      filterCatalogProducts(products, 'Mouse', 'Oficina')
    ).toEqual([]);
  });

});
