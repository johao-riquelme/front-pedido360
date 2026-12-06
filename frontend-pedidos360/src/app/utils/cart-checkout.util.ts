import type { Product } from '../models/product.model';

interface CheckoutCartItem {
  product: Product;
  quantity: number;
}

export interface CheckoutValidationResult {
  updated: CheckoutCartItem[];
  issues: string[];
  priceChanged: boolean;
  total: number;
}

export function calculateCartTotal(
  cart: readonly CheckoutCartItem[]
): number {

  return cart.reduce(
    (sum, item) =>
      sum + (item.product.precio || 0) * item.quantity,
    0
  );
}

export function countCartItems(
  cart: readonly CheckoutCartItem[]
): number {

  return cart.reduce(
    (sum, item) => sum + item.quantity,
    0
  );
}

export function validateCheckoutCart(
  cart: readonly CheckoutCartItem[],
  catalog: readonly Product[]
): CheckoutValidationResult {

  const updated: CheckoutCartItem[] = [];
  const issues: string[] = [];
  const seen = new Set<number>();
  let priceChanged = false;
  let total = 0;

  for (const item of cart) {
    const id = item.product.id;
    if (typeof id !== 'number' || !Number.isSafeInteger(id) ||
        id <= 0 || seen.has(id)) {
      issues.push('Hay productos inválidos o repetidos. Retíralos del carrito.');
      updated.push(item);
      continue;
    }
    seen.add(id);
    const product = catalog.find(p => p.id === id);
    if (!product) {
      issues.push(`${item.product.nombre} ya no está disponible. Retíralo del carrito.`);
      updated.push(item);
      continue;
    }
    if (!Number.isSafeInteger(product.precio) || product.precio < 0 ||
        !Number.isSafeInteger(product.stock) || product.stock < 0) {
      issues.push(`No se pudo validar el precio o stock de ${product.nombre}.`);
      updated.push(item);
      continue;
    }
    updated.push({ product, quantity: item.quantity });
    if (!Number.isSafeInteger(item.quantity) || item.quantity <= 0) {
      issues.push(`La cantidad de ${product.nombre} no es válida. Retíralo y agrégalo nuevamente.`);
      continue;
    }
    if (item.quantity > product.stock) {
      issues.push(`${product.nombre}: solo hay ${product.stock} unidades disponibles. Ajusta o retira el producto.`);
    }
    if (item.product.precio !== product.precio) priceChanged = true;
    total += product.precio * item.quantity;
  }

  return {
    updated,
    issues,
    priceChanged,
    total
  };
}
