import type { Product } from '../models/product.model';

type ProductView = 'admin' | 'customer';

const DEFAULT_IMAGE = 'photo-1526738549149-8e07eca6c147';

const PRODUCT_IMAGES = [
  {
    keywords: ['mouse', 'ratón', 'raton'],
    image: 'photo-1615663245857-ac93bb7c39e7'
  },
  {
    keywords: ['teclado', 'keyboard'],
    image: 'photo-1587829741301-dc798b83add3'
  },
  {
    keywords: ['laptop', 'notebook', 'macbook', 'computador'],
    image: 'photo-1517336714731-489689fd1ca8'
  },
  {
    keywords: ['monitor', 'pantalla'],
    image: 'photo-1527443224154-c4a3942d3acf'
  },
  {
    keywords: ['audifono', 'headphone', 'auricular'],
    image: 'photo-1505740420928-5e560c06d30e'
  }
];

export function fallbackProductImage(
  view: ProductView = 'admin'
): string {
  const width = view === 'customer' ? 800 : 400;

  return `https://images.unsplash.com/${DEFAULT_IMAGE}?w=${width}&auto=format&fit=crop&q=80`;
}

export function productImage(
  product: Partial<Product> | null | undefined,
  view: ProductView = 'admin'
): string {

  const imageUrl = product?.imagenUrl;

  if (view === 'customer') {

    if (
      imageUrl &&
      imageUrl.startsWith('http') &&
      !imageUrl.includes('picsum')
    ) {
      return imageUrl;
    }

  } else {

    if (imageUrl && imageUrl.trim().startsWith('http')) {
      return imageUrl.trim();
    }

  }

  const name = (product?.nombre || '').toLowerCase();

  const match = PRODUCT_IMAGES.find(entry =>
    entry.keywords.some(keyword =>
      name.includes(keyword)
    )
  );

  const width = view === 'customer' ? 800 : 400;

  if (match) {
    return `https://images.unsplash.com/${match.image}?w=${width}&auto=format&fit=crop&q=80`;
  }

  if (
    view === 'customer' &&
    (name.includes('silla') || name.includes('chair'))
  ) {
    return `https://images.unsplash.com/photo-1580481072645-022f9a6d1270?w=${width}&auto=format&fit=crop&q=80`;
  }

  return fallbackProductImage(view);
}

export function listProductCategories(
  products: readonly Product[]
): string[] {

  return Array.from(new Set(
    products
      .map(product => product.categoria?.trim())
      .filter((category): category is string => !!category)
  )).sort((a, b) => a.localeCompare(b, 'es'));
}

export function filterCatalogProducts<T extends Product>(
  products: readonly T[],
  searchQuery: string,
  selectedCategory: string
): T[] {

  const query = searchQuery.toLowerCase().trim();

  return products.filter(product => {

    const nombre = (product.nombre || '').toLowerCase();
    const categoria = (product.categoria || '').toLowerCase();

    return (
      nombre.includes(query) ||
      categoria.includes(query)
    ) && (
      !selectedCategory ||
      product.categoria === selectedCategory
    );
  });
}

export function productDescription(product: Partial<Product> | null | undefined): string {
  if (product?.descripcion) {
    return product.descripcion;
  }
  const name = (product?.nombre || '').toLowerCase();
  if (name.includes('mouse')) {
    return 'Sensor óptico de alta precisión, diseño ergonómico y conexión inalámbrica 2.4GHz de baja latencia.';
  }
  if (name.includes('teclado')) {
    return 'Switches mecánicos de alta durabilidad, retroiluminación y estructura reforzada para uso intensivo.';
  }
  if (
    name.includes('laptop') ||
    name.includes('notebook')
  ) {
    return 'Procesador de alto rendimiento, pantalla FHD y batería de larga duración ideal para trabajo corporativo.';
  }

  if (name.includes('monitor')) {
    return 'Panel IPS con colores nítidos, tasa de refresco fluida y filtro de protección ocular para largas jornadas.';
  }

  if (name.includes('audifono')) {
    return 'Aislamiento acústico pasivo, micrófono HD integrado y almohadillas confortables de memoria.';
  }

  return 'Equipamiento tecnológico corporativo de alta calidad con garantía y soporte directo.';

}
