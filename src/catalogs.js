import * as XLSX from 'xlsx';

export const PRODUCT_CATEGORY = 'Media > Books > Print Books';
export const TYPE = 'Libro Físico';
export const PUBLISHED = 'true';
export const OPTION1_NAME = 'Procedencia';
export const INVENTORY_TRACKER = 'shopify';
export const INVENTORY_POLICY = 'deny';
export const FULFILLMENT_SERVICE = 'manual';
export const REQUIRES_SHIPPING = 'true';
export const TAXABLE = 'true';
export const IMAGE_POSITION = 1;
export const DEFAULT_IMAGE_SRC = 'https://caballitosdeldiablo.com/cdn/shop/files/logo_crema_63502b17.png';
export const GIFT_CARD = 'false';
export const WEIGHT_UNIT = 'kg';
export const LEIDO = 'false';

export const CSV_HEADER = [
  'Handle', 'Title', 'Body (HTML)', 'Vendor', 'Product Category', 'Type', 'Tags',
  'Published', 'Option1 Name', 'Option1 Value', 'Option1 Linked To', 'Option2 Name',
  'Option2 Value', 'Option2 Linked To', 'Option3 Name', 'Option3 Value', 'Option3 Linked To',
  'Variant SKU', 'Variant Grams', 'Variant Inventory Tracker', 'Variant Inventory Qty',
  'Variant Inventory Policy', 'Variant Fulfillment Service', 'Variant Price',
  'Variant Compare At Price', 'Variant Requires Shipping', 'Variant Taxable',
  'Unit Price Total Measure', 'Unit Price Total Measure Unit', 'Unit Price Base Measure',
  'Unit Price Base Measure Unit', 'Variant Barcode', 'Image Src', 'Image Position',
  'Image Alt Text', 'Gift Card', 'SEO Title', 'SEO Description',
  'Google Shopping / Google Product Category', 'Google Shopping / Gender',
  'Google Shopping / Age Group', 'Google Shopping / MPN', 'Google Shopping / Condition',
  'Google Shopping / Custom Product', 'Google Shopping / Custom Label 0',
  'Google Shopping / Custom Label 1', 'Google Shopping / Custom Label 2',
  'Google Shopping / Custom Label 3', 'Google Shopping / Custom Label 4',
  'Páginas (product.metafields.book.pages)', 'Editorial (product.metafields.book.publisher)',
  'Leído (product.metafields.book.read)', 'Proveedor (product.metafields.book.vendor)',
  'Autor (product.metafields.custom.author)', 'Karrot Created ID (product.metafields.karrot.created_id)',
  'Karrot Updated At (product.metafields.karrot.updated_at)',
  'Tipo de cubierta de libro (product.metafields.shopify.book-cover-type)',
  'Género (product.metafields.shopify.genre)',
  'Versión de idioma (product.metafields.shopify.language-version)',
  'Público objetivo (product.metafields.shopify.target-audience)', 'Variant Image',
  'Variant Weight Unit', 'Variant Tax Code', 'Cost per item', 'Status',
];

export const METAFIELD_HEADERS = [
  'Páginas (product.metafields.book.pages)', 'Editorial (product.metafields.book.publisher)',
  'Leído (product.metafields.book.read)', 'Proveedor (product.metafields.book.vendor)',
  'Autor (product.metafields.custom.author)', 'Karrot Created ID (product.metafields.karrot.created_id)',
  'Karrot Updated At (product.metafields.karrot.updated_at)',
  'Tipo de cubierta de libro (product.metafields.shopify.book-cover-type)',
  'Género (product.metafields.shopify.genre)',
  'Versión de idioma (product.metafields.shopify.language-version)',
  'Público objetivo (product.metafields.shopify.target-audience)',
];

export const MAIN_HEADER = CSV_HEADER.filter((h) => !METAFIELD_HEADERS.includes(h));

export function stripAccents(value) {
  return String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

export function cleanText(value) {
  if (value === null || value === undefined) return '';
  return String(value).replace(/\s+/g, ' ').trim();
}

export function slugify(value) {
  return stripAccents(cleanText(value))
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .replace(/-{2,}/g, '-');
}

export function digitsOnly(value) {
  return cleanText(value).replace(/[^0-9]/g, '');
}

export function toNumber(value, fallback = 0) {
  if (value === null || value === undefined || value === '') return fallback;

  const raw = typeof value === 'number' ? String(value) : String(value).trim();
  if (!raw) return fallback;

  const normalized = raw.replace(/\s+/g, '').replace(',', '.');
  if (!/^\d+(\.\d+)?$/.test(normalized)) return fallback;

  const n = Number.parseFloat(normalized);
  return Number.isFinite(n) ? n : fallback;
}

export function shouldSkipQuantity(value, threshold = 1) {
  const safeThreshold = Number.isFinite(threshold) ? threshold : 1;
  if (safeThreshold <= 0) return false;
  const quantity = toNumber(value, 0);
  return quantity < safeThreshold;
}

export function escapeHtml(value) {
  return cleanText(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function toBodyHtml(value) {
  const text = cleanText(value);
  if (!text) return '';
  return text
    .split(/\n{2,}|\r\n\r\n/)
    .map((p) => p.trim())
    .filter(Boolean)
    .map((p) => `<p>${escapeHtml(p)}</p>`)
    .join('\n');
}

export function csvField(value) {
  const str = value === null || value === undefined ? '' : String(value);
  if (/[",\n\r]/.test(str)) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

export function csvRow(values) {
  return values.map(csvField).join(',') + '\n';
}

export function makeUnique(base, seen, disambiguator) {
  if (!seen.has(base)) {
    seen.add(base);
    return base;
  }

  const withDisambiguator = disambiguator ? `${base}-${disambiguator}` : base;
  if (withDisambiguator !== base && !seen.has(withDisambiguator)) {
    seen.add(withDisambiguator);
    return withDisambiguator;
  }

  let n = 2;
  let candidate = `${withDisambiguator}-${n}`;
  while (seen.has(candidate)) {
    n += 1;
    candidate = `${withDisambiguator}-${n}`;
  }

  seen.add(candidate);
  return candidate;
}

export function projectRow(row, header) {
  return header.map((key) => (row[key] === undefined ? '' : row[key]));
}

function normalizeHeader(value) {
  return stripAccents(cleanText(value)).toUpperCase();
}

function isReadStatus(value) {
  return stripAccents(cleanText(value)).toLowerCase() === 'leido';
}

function normalizeConditionTag(value) {
  const cleaned = cleanText(value);
  if (!cleaned) return '';
  if (isReadStatus(cleaned)) return 'LEÍDO';
  return cleaned;
}

function getOriginValue(consignmentType, vendor) {
  if (consignmentType === 'virtual') return `CONSIGNACION ${vendor} VIRTUAL`;
  if (consignmentType === 'consignment') return `CONSIGNACION ${vendor}`;
  return 'PROPIO';
}

function getVendorName(consignmentType, vendor) {
  if (consignmentType === 'virtual') return `${vendor}-CONSIGNACION-VIRTUAL`;
  if (consignmentType === 'consignment') return `${vendor}-CONSIGNACION`;
  return vendor;
}

export const catalogs = {
  icaro: {
    label: 'Icaro',
    vendor: 'ICARO',
    status: 'active',
    fileName: 'icaro_import.csv',
    readCatalog(rows) {
      const headerRowIndex = rows.findIndex((row) => Array.isArray(row) && row.includes('ISBN') && row.includes('NOMBRE LIBRO'));
      const startIndex = headerRowIndex >= 0 ? headerRowIndex + 1 : 0;
      const header = (headerRowIndex >= 0 ? rows[headerRowIndex] : []).map((h) => cleanText(h));
      const col = (name) => header.indexOf(name);

      const idx = {
        isbn: col('ISBN'),
        categoria: col('CATEGORIA'),
        titulo: col('NOMBRE LIBRO'),
        autor: col('AUTOR'),
        editorial: col('EDITORIAL'),
        cantidad: col('CANTIDAD'),
        precio: col('PVP'),
        linkImagen: col('link imagen'),
      };

      return rows.slice(startIndex).map((row) => ({
        isbn: cleanText(row[idx.isbn]),
        categoria: cleanText(row[idx.categoria]),
        titulo: cleanText(row[idx.titulo]),
        autor: cleanText(row[idx.autor]),
        editorial: cleanText(row[idx.editorial]),
        cantidad: toNumber(row[idx.cantidad]),
        precio: toNumber(row[idx.precio]),
        linkImagen: cleanText(row[idx.linkImagen]),
      }));
    },
    convertRow(book, seenHandles, seenSkus, consignmentType = 'none', status = this.status, defaultImageSrc = DEFAULT_IMAGE_SRC) {
      const title = book.titulo;
      const isbnDigits = digitsOnly(book.isbn);
      const barcode = isbnDigits;
      const imageSrc = book.linkImagen || defaultImageSrc;
      const consignmentSuffix = consignmentType === 'virtual' ? 'CONSIG-VIRTUAL' : 'CONSIG';
      const handleBase = [
        slugify(title) || slugify(book.editorial) || 'producto',
        consignmentType === 'none' ? '' : slugify(this.vendor),
        consignmentType === 'none' ? '' : consignmentSuffix.toLowerCase(),
      ].filter(Boolean).join('-');
      const handle = makeUnique(handleBase, seenHandles, isbnDigits.slice(-6) || book.editorial || 'icaro');
      const skuBase = consignmentType === 'none'
        ? `ICARO-${isbnDigits || slugify(title) || 'CONV'}`
        : `ICARO-${isbnDigits || slugify(title) || 'CONV'}-${consignmentSuffix}`;
      const sku = makeUnique(skuBase, seenSkus);
      const originValue = getOriginValue(consignmentType, this.vendor);
      const bodyHtml = toBodyHtml(title);
      const seoDescription = cleanText(`${book.autor} ${book.editorial}` || title).slice(0, 320);
      const tags = [book.autor, book.categoria, book.editorial].filter(Boolean).join(', ');

      return {
        Handle: handle,
        Title: title,
        'Body (HTML)': bodyHtml,
        Vendor: getVendorName(consignmentType, this.vendor),
        'Product Category': PRODUCT_CATEGORY,
        Type: TYPE,
        Tags: tags,
        Published: PUBLISHED,
        'Option1 Name': OPTION1_NAME,
        'Option1 Value': originValue,
        'Variant SKU': sku,
        'Variant Grams': '',
        'Variant Inventory Tracker': INVENTORY_TRACKER,
        'Variant Inventory Qty': book.cantidad || 0,
        'Variant Inventory Policy': INVENTORY_POLICY,
        'Variant Fulfillment Service': FULFILLMENT_SERVICE,
        'Variant Price': book.precio ? book.precio.toFixed(2) : '',
        'Variant Requires Shipping': REQUIRES_SHIPPING,
        'Variant Taxable': TAXABLE,
        'Variant Barcode': barcode,
        'Image Src': imageSrc,
        'Image Position': IMAGE_POSITION,
        'Image Alt Text': title,
        'Gift Card': GIFT_CARD,
        'SEO Title': title,
        'SEO Description': seoDescription,
        'Páginas (product.metafields.book.pages)': '',
        'Editorial (product.metafields.book.publisher)': book.editorial,
        'Leído (product.metafields.book.read)': LEIDO,
        'Proveedor (product.metafields.book.vendor)': this.vendor,
        'Autor (product.metafields.custom.author)': book.autor,
        'Variant Weight Unit': WEIGHT_UNIT,
        Status: status,
      };
    },
    shouldSkip(book, threshold = 1) {
      if (!book.titulo || !book.precio || book.precio <= 0) return true;
      return shouldSkipQuantity(book.cantidad, threshold);
    },
  },
  siglo: {
    label: 'Siglo',
    vendor: 'SIGLO',
    status: 'active',
    fileName: 'siglo_import.csv',
    readCatalog(rows) {
      const header = rows[0].map((h) => cleanText(h));
      const col = (name) => header.indexOf(name);

      const idx = {
        editorial: col('EDITORIAL'),
        codigo: col('CODIGO'),
        linkImagen: col('LINK_IMAGEN'),
        isbn: col('ISBN'),
        idbarras: col('IDBARRAS'),
        titulo: col('TITULO'),
        autor: col('AUTOR'),
        precio: col('PRECIO'),
        bodega: col('BODEGA'),
        paginas: col('PAGINAS'),
        formato: col('FORMATO'),
        peso: col('PESO'),
        resena: col('RESEÑA'),
      };

      return rows.slice(1).map((row) => ({
        editorial: cleanText(row[idx.editorial]),
        codigo: cleanText(row[idx.codigo]),
        linkImagen: cleanText(row[idx.linkImagen]),
        isbn: cleanText(row[idx.isbn]),
        idbarras: cleanText(row[idx.idbarras]),
        titulo: cleanText(row[idx.titulo]),
        autor: cleanText(row[idx.autor]),
        precio: toNumber(row[idx.precio]),
        bodega: toNumber(row[idx.bodega]),
        paginas: cleanText(row[idx.paginas]),
        formato: cleanText(row[idx.formato]),
        peso: toNumber(row[idx.peso]),
        resena: cleanText(row[idx.resena]),
      }));
    },
    convertRow(book, seenHandles, seenSkus, consignmentType = 'none', status = this.status, defaultImageSrc = DEFAULT_IMAGE_SRC) {
      const title = book.titulo;
      const isbnDigits = digitsOnly(book.isbn) || digitsOnly(book.idbarras) || digitsOnly(book.codigo);
      const barcode = digitsOnly(book.idbarras) || isbnDigits;
      const imageSrc = book.linkImagen || defaultImageSrc;
      const consignmentSuffix = consignmentType === 'virtual' ? 'CONSIG-VIRTUAL' : 'CONSIG';
      const handleBase = [
        slugify(title) || slugify(book.codigo) || 'producto',
        consignmentType === 'none' ? '' : slugify(this.vendor),
        consignmentType === 'none' ? '' : consignmentSuffix.toLowerCase(),
      ].filter(Boolean).join('-');
      const handle = makeUnique(handleBase, seenHandles, isbnDigits.slice(-6) || book.codigo);
      const skuBase = consignmentType === 'none'
        ? `SIGLO-${isbnDigits || book.codigo}-CONV`
        : `SIGLO-${isbnDigits || book.codigo}-${consignmentSuffix}`;
      const sku = makeUnique(skuBase, seenSkus);
      const originValue = getOriginValue(consignmentType, this.vendor);
      const bodyHtml = toBodyHtml(book.resena);
      const seoDescription = cleanText(book.resena).slice(0, 320);

      return {
        Handle: handle,
        Title: title,
        'Body (HTML)': bodyHtml,
        Vendor: getVendorName(consignmentType, this.vendor),
        'Product Category': PRODUCT_CATEGORY,
        Type: TYPE,
        Tags: book.autor,
        Published: PUBLISHED,
        'Option1 Name': OPTION1_NAME,
        'Option1 Value': originValue,
        'Variant SKU': sku,
        'Variant Grams': book.peso || '',
        'Variant Inventory Tracker': INVENTORY_TRACKER,
        'Variant Inventory Qty': book.bodega,
        'Variant Inventory Policy': INVENTORY_POLICY,
        'Variant Fulfillment Service': FULFILLMENT_SERVICE,
        'Variant Price': book.precio.toFixed(2),
        'Variant Requires Shipping': REQUIRES_SHIPPING,
        'Variant Taxable': TAXABLE,
        'Variant Barcode': barcode,
        'Image Src': imageSrc,
        'Image Position': IMAGE_POSITION,
        'Image Alt Text': title,
        'Gift Card': GIFT_CARD,
        'SEO Title': title,
        'SEO Description': seoDescription,
        'Páginas (product.metafields.book.pages)': book.paginas,
        'Editorial (product.metafields.book.publisher)': book.editorial,
        'Leído (product.metafields.book.read)': LEIDO,
        'Proveedor (product.metafields.book.vendor)': this.vendor,
        'Autor (product.metafields.custom.author)': book.autor,
        'Variant Weight Unit': WEIGHT_UNIT,
        Status: status,
      };
    },
    shouldSkip(book, threshold = 1) {
      if (!book.titulo || !book.precio || book.precio <= 0) return true;
      return shouldSkipQuantity(book.bodega, threshold);
    },
  },
  caballitos: {
    label: 'Caballitos',
    vendor: 'CABALLITOS',
    status: 'active',
    fileName: 'caballitos_import.csv',
    readCatalog(rows) {
      const headerRowIndex = rows.findIndex((row) => {
        if (!Array.isArray(row)) return false;
        const normalized = row.map((cell) => normalizeHeader(cell));
        return normalized.includes('ISBN') && normalized.includes('TITULO');
      });
      const startIndex = headerRowIndex >= 0 ? headerRowIndex + 1 : 0;
      const header = (headerRowIndex >= 0 ? rows[headerRowIndex] : []).map((h) => normalizeHeader(h));
      const col = (name) => header.indexOf(name);

      const idx = {
        isbn: col('ISBN'),
        titulo: col('TITULO'),
        autor: col('AUTOR'),
        editorial: col('EDITORIAL'),
        categoria: col('CATEGORIA'),
        estado: col('ESTADO'),
        proveedor: col('PROVEEDOR'),
        costo: col('COSTO'),
        precio: col('PVP'),
        cantidad: col('CANTIDAD'),
        linkImagen: col('IMAGEN'),
      };

      return rows.slice(startIndex).map((row) => ({
        isbn: cleanText(row[idx.isbn]),
        titulo: cleanText(row[idx.titulo]),
        autor: cleanText(row[idx.autor]),
        editorial: cleanText(row[idx.editorial]),
        categoria: cleanText(row[idx.categoria]),
        estado: cleanText(row[idx.estado]),
        proveedor: cleanText(row[idx.proveedor]),
        costo: toNumber(row[idx.costo]),
        precio: toNumber(row[idx.precio]),
        cantidad: toNumber(row[idx.cantidad]),
        linkImagen: cleanText(row[idx.linkImagen]),
      }));
    },
    convertRow(book, seenHandles, seenSkus, consignmentType = 'none', status = this.status, defaultImageSrc = DEFAULT_IMAGE_SRC) {
      const title = book.titulo;
      const vendor = book.proveedor || this.vendor;
      const vendorSlug = slugify(vendor) || slugify(this.vendor);
      const skuVendor = vendorSlug.toUpperCase() || this.vendor;
      const isbnDigits = digitsOnly(book.isbn);
      const barcode = isbnDigits;
      const imageSrc = book.linkImagen || defaultImageSrc;
      const consignmentSuffix = consignmentType === 'virtual' ? 'CONSIG-VIRTUAL' : 'CONSIG';
      const handleBase = [
        slugify(title) || slugify(book.editorial) || 'producto',
        consignmentType === 'none' ? '' : vendorSlug,
        consignmentType === 'none' ? '' : consignmentSuffix.toLowerCase(),
      ].filter(Boolean).join('-');
      const handle = makeUnique(handleBase, seenHandles, isbnDigits.slice(-6) || slugify(book.editorial) || vendorSlug || 'caballitos');
      const skuBase = consignmentType === 'none'
        ? `${skuVendor}-${isbnDigits || slugify(title) || 'CONV'}`
        : `${skuVendor}-${isbnDigits || slugify(title) || 'CONV'}-${consignmentSuffix}`;
      const sku = makeUnique(skuBase, seenSkus);
      const originValue = getOriginValue(consignmentType, vendor);
      const bodyHtml = toBodyHtml(title);
      const seoDescription = cleanText(`${book.autor} ${book.editorial}` || title).slice(0, 320);
      const tags = [book.autor, book.categoria, normalizeConditionTag(book.estado)].filter(Boolean).join(', ');
      const isRead = isReadStatus(book.estado) ? 'true' : LEIDO;

      return {
        Handle: handle,
        Title: title,
        'Body (HTML)': bodyHtml,
        Vendor: getVendorName(consignmentType, vendor),
        'Product Category': PRODUCT_CATEGORY,
        Type: TYPE,
        Tags: tags,
        Published: PUBLISHED,
        'Option1 Name': OPTION1_NAME,
        'Option1 Value': originValue,
        'Variant SKU': sku,
        'Variant Grams': '',
        'Variant Inventory Tracker': INVENTORY_TRACKER,
        'Variant Inventory Qty': book.cantidad || 0,
        'Variant Inventory Policy': INVENTORY_POLICY,
        'Variant Fulfillment Service': FULFILLMENT_SERVICE,
        'Variant Price': book.precio ? book.precio.toFixed(2) : '',
        'Variant Requires Shipping': REQUIRES_SHIPPING,
        'Variant Taxable': TAXABLE,
        'Variant Barcode': barcode,
        'Image Src': imageSrc,
        'Image Position': IMAGE_POSITION,
        'Image Alt Text': title,
        'Gift Card': GIFT_CARD,
        'SEO Title': title,
        'SEO Description': seoDescription,
        'Páginas (product.metafields.book.pages)': '',
        'Editorial (product.metafields.book.publisher)': book.editorial,
        'Leído (product.metafields.book.read)': isRead,
        'Proveedor (product.metafields.book.vendor)': vendor,
        'Autor (product.metafields.custom.author)': book.autor,
        'Variant Weight Unit': WEIGHT_UNIT,
        'Cost per item': book.costo > 0 ? book.costo.toFixed(2) : '',
        Status: status,
      };
    },
    shouldSkip(book, threshold = 1) {
      if (!book.titulo || !book.precio || book.precio <= 0) return true;
      return shouldSkipQuantity(book.cantidad, threshold);
    },
  },
};

export function buildCatalogCsv(workbook, catalogKey, options = {}) {
  const catalog = catalogs[catalogKey];
  if (!catalog) {
    throw new Error(`Unsupported catalog: ${catalogKey}`);
  }

  const skipThreshold = Number.isFinite(Number(options.skipThreshold))
    ? Number(options.skipThreshold)
    : 1;
  const consignmentType = ['none', 'consignment', 'virtual'].includes(options.consignmentType)
    ? options.consignmentType
    : 'none';
  const status = ['active', 'draft'].includes(options.status) ? options.status : 'active';
  const defaultImageSrc = options.defaultImageSrc !== undefined
    ? cleanText(options.defaultImageSrc)
    : DEFAULT_IMAGE_SRC;

  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
  const books = catalog.readCatalog(rows);
  const seenHandles = new Set();
  const seenSkus = new Set();

  const lines = [csvRow(MAIN_HEADER)];
  let count = 0;

  for (const book of books) {
    const shouldSkip = catalog.shouldSkip(book, skipThreshold);
    if (shouldSkip) continue;
    const row = catalog.convertRow(book, seenHandles, seenSkus, consignmentType, status, defaultImageSrc);
    lines.push(csvRow(projectRow(row, MAIN_HEADER)));
    count += 1;
  }

  return { csvText: lines.join(''), fileName: catalog.fileName, count };
}

const REQUIRED_COLUMNS = {
  icaro: ['ISBN', 'NOMBRE LIBRO', 'AUTOR', 'EDITORIAL', 'CANTIDAD', 'PVP'],
  siglo: ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL', 'PRECIO', 'BODEGA'],
  caballitos: ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL', 'CATEGORIA', 'ESTADO', 'PROVEEDOR', 'PVP', 'CANTIDAD'],
};

const DISTINCTIVE_COLUMNS = {
  icaro: ['NOMBRE LIBRO', 'LINK IMAGEN'],
  siglo: ['BODEGA', 'PRECIO', 'IDBARRAS', 'LINK_IMAGEN', 'RESENA'],
  caballitos: ['ESTADO', 'PROVEEDOR', 'COSTO', 'IMAGEN'],
};

function findBestHeaderForColumns(rows, columns) {
  let header = [];
  let bestMatches = 0;

  for (const row of rows) {
    if (!Array.isArray(row)) continue;
    const normalized = row.map((cell) => normalizeHeader(cell));
    const matches = columns.filter((key) => normalized.includes(key)).length;
    if (matches > bestMatches) {
      bestMatches = matches;
      header = normalized;
    }
  }

  return { header, matches: bestMatches };
}

export function detectCatalogKey(rows) {
  if (!Array.isArray(rows) || rows.length === 0) return null;

  const scores = Object.keys(catalogs).map((key) => {
    const required = REQUIRED_COLUMNS[key] || [];
    const distinctive = DISTINCTIVE_COLUMNS[key] || [];
    const { header, matches } = findBestHeaderForColumns(rows, required);
    const allMatched = required.length > 0 && matches === required.length;
    const distinctiveMatches = distinctive.filter((col) => header.includes(col)).length;
    const ratio = required.length > 0 ? matches / required.length : 0;

    return { key, matches, allMatched, distinctiveMatches, ratio };
  });

  const exactMatches = scores
    .filter((s) => s.allMatched)
    .sort((a, b) => b.matches - a.matches);
  if (exactMatches.length > 0) {
    return exactMatches[0].key;
  }

  const heuristicMatches = scores
    .filter((s) => s.distinctiveMatches > 0 && s.ratio >= 0.5)
    .sort((a, b) => (b.distinctiveMatches - a.distinctiveMatches) || (b.ratio - a.ratio));

  return heuristicMatches.length > 0 ? heuristicMatches[0].key : null;
}

export function validateCatalogSchema(rows, catalogKey) {
  const catalog = catalogs[catalogKey];
  if (!catalog) {
    throw new Error(`Unsupported catalog: ${catalogKey}`);
  }

  if (!Array.isArray(rows) || rows.length === 0) {
    return { valid: false, errors: ['Empty workbook'] };
  }

  const required = REQUIRED_COLUMNS[catalogKey] || [];
  const { header } = findBestHeaderForColumns(rows, required);
  const missing = required.filter((key) => !header.includes(key));

  if (missing.length === 0) {
    return { valid: true, errors: [] };
  }

  const suggestedKey = detectCatalogKey(rows);
  if (suggestedKey && suggestedKey !== catalogKey) {
    const suggestedLabel = catalogs[suggestedKey].label;
    return {
      valid: false,
      suggestedCatalog: suggestedKey,
      errors: [
        `Este archivo parece ser del catálogo de ${suggestedLabel}. ¿Quieres decir ${suggestedLabel}? (Faltan columnas requeridas para ${catalog.label}: ${missing.join(', ')})`,
      ],
    };
  }

  return {
    valid: false,
    errors: [`Faltan columnas requeridas: ${missing.join(', ')}`],
  };
}
