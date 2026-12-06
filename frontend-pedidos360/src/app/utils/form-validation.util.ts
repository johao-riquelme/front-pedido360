import type { Product } from '../models/product.model';

interface ProductFormValues {
  nombre: string;
  precio: number | null;
  stock: number | null;
  imagenUrl: string;
}
type OrderValidation =
  | { ok: true; total: number }
  | { ok: false; error: string };

function isPositiveInteger(value: unknown): value is number {
  return typeof value === 'number' &&
    Number.isSafeInteger(value) &&
    value > 0;
}
function isNonNegativeInteger(value: unknown): value is number {
  return typeof value === 'number' &&
    Number.isSafeInteger(value) &&
    value >= 0;
}
export function isValidImageUrl(value: string): boolean {
  const trimmed = value.trim();
  if (!trimmed) return true;
  if (!/^https?:\/\//i.test(trimmed) || /\s/.test(trimmed)) {
    return false;
  }

  try {
    const url = new URL(trimmed);
    return (
      (url.protocol === 'http:' || url.protocol === 'https:') &&
      !!url.hostname &&
      !url.username &&
      !url.password
    );
  } catch {
    return false;
  }
}
export function validateProductForm(
  values: ProductFormValues
): string | null {
  if (!values.nombre.trim()) {
    return 'El nombre del producto no puede estar en blanco.';
  }

  if (!isPositiveInteger(values.precio)) {
    return 'Debe ingresar un precio entero mayor a $0.';
  }

  if (!isNonNegativeInteger(values.stock)) {
    return 'Debe ingresar un stock entero válido (mínimo 0).';
  }

  if (!isValidImageUrl(values.imagenUrl)) {
    return 'Ingrese una URL de imagen válida con http:// o https://, sin credenciales.';
  }

  return null;
}

export function calculateOrderTotal(
  product: Pick<Product, 'precio'> | undefined,
  quantity: unknown
): number | null {

  if (
    !product ||
    !isPositiveInteger(product.precio) ||
    !isPositiveInteger(quantity)
  ) {
    return null;
  }
  const total = product.precio * quantity;
  return isPositiveInteger(total) ? total : null;
}
export function validateOrderSelection(
  product: Pick<Product, 'precio' | 'stock' | 'nombre'>,
  quantity: unknown
): OrderValidation {
  if (!isPositiveInteger(quantity)) {
    return {
      ok: false,
      error: 'Debe ingresar una cantidad entera mayor a 0.'
    };
  }
  if (!isNonNegativeInteger(product.stock)) {
    return {
      ok: false,
      error: 'El stock del producto no es válido. Sincronice el catálogo.'
    };
  }
  if (quantity > product.stock) {
    return {
      ok: false,
      error: `Stock insuficiente. Solo quedan ${product.stock} unidades de ${product.nombre}.`
    };
  }
  const total = calculateOrderTotal(product, quantity);
  if (total === null) {
    return {
      ok: false,
      error: 'El precio o monto total no es válido. Revise el catálogo.'
    };
  }
  return {
    ok: true,
    total
  };
}