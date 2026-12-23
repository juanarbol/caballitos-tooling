import { describe, it, expect } from 'vitest';
import { validateCatalogSchema, detectCatalogKey, buildCatalogCsv, catalogs, DEFAULT_IMAGE_SRC, IMAGE_POSITION } from './catalogs';
import * as XLSX from 'xlsx';

describe('catalog schema validation', () => {
  it('accepts a valid Icaro workbook header', () => {
    const rows = [
      ['ISBN', 'AÑO', 'CATEGORIA', 'NOMBRE LIBRO', 'AUTOR', 'EDITORIAL', 'CANTIDAD', 'PVP', 'link imagen'],
      ['9781234567890', '', 'ADMINISTRACION', 'Mi libro', 'Autor X', 'Editorial Y', '3', '12000', 'https://example.com/img.jpg'],
    ];

    expect(validateCatalogSchema(rows, 'icaro')).toEqual({ valid: true, errors: [] });
  });

  it('accepts an Icaro workbook when the header starts after introductory rows', () => {
    const rows = [
      ['CATALOGO DE LIBROS', '', '', '', '', '', '', '', ''],
      ['Listado para Librerias y Libreros  08/09/2026', '', '', '', '', '', '', '', ''],
      ['ISBN', 'AÑO', 'CATEGORIA', 'NOMBRE LIBRO', 'AUTOR', 'EDITORIAL', 'CANTIDAD', 'PVP', 'link imagen'],
      ['9781234567890', '', 'ADMINISTRACION', 'Mi libro', 'Autor X', 'Editorial Y', '4', '12000', 'https://example.com/img.jpg'],
    ];

    expect(validateCatalogSchema(rows, 'icaro')).toEqual({ valid: true, errors: [] });
  });

  it('rejects a missing column for Icaro', () => {
    const rows = [
      ['ISBN', 'NOMBRE LIBRO', 'AUTOR', 'EDITORIAL', 'CANTIDAD'],
      ['9781234567890', 'Mi libro', 'Autor X', 'Editorial Y', '3'],
    ];

    expect(validateCatalogSchema(rows, 'icaro').valid).toBe(false);
  });

  it('accepts a valid Siglo workbook header', () => {
    const rows = [
      ['ISBN', 'CODIGO', 'TIPO', 'TITULO', 'AUTOR', 'EDITORIAL', 'BODEGA', 'PRECIO', 'LINK_IMAGEN', 'RESEÑA'],
      ['9781234567890', 'A-100', 'Libro', 'Libro del siglo', 'Autor Z', 'Editorial W', '11', '15000', 'https://example.com/img.jpg', 'Revisión'],
    ];

    expect(validateCatalogSchema(rows, 'siglo')).toEqual({ valid: true, errors: [] });
  });

  it('accepts a valid Caballitos workbook header with trailing whitespace', () => {
    const rows = [
      ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL  ', 'CATEGORIA', 'ESTADO', 'PROVEEDOR', 'COSTO', 'PVP', 'CANTIDAD', 'IMAGEN '],
      ['00599', 'LA COLUMNA DE LEO', 'LEÓN DE GREIFF', 'AUTORES ANTIOQUEÑOS', 'LITERATURA COLOMBIANA', 'LEIDO ', 'CABALLITOS', '', '30000', '0', ''],
    ];

    expect(validateCatalogSchema(rows, 'caballitos')).toEqual({ valid: true, errors: [] });
  });

  it('rejects a missing column for Caballitos', () => {
    const rows = [
      ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL', 'CATEGORIA', 'ESTADO', 'PROVEEDOR', 'CANTIDAD'],
      ['00599', 'LA COLUMNA DE LEO', 'LEÓN DE GREIFF', 'AUTORES ANTIOQUEÑOS', 'LITERATURA COLOMBIANA', 'LEIDO ', 'CABALLITOS', '1'],
    ];

    const result = validateCatalogSchema(rows, 'caballitos');
    expect(result.valid).toBe(false);
    expect(result.errors[0]).not.toContain('Quieres decir');
  });

  it('suggests the detected vendor when a file belongs to a different catalog', () => {
    const caballitosRows = [
      ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL  ', 'CATEGORIA', 'ESTADO', 'PROVEEDOR', 'COSTO', 'PVP', 'CANTIDAD', 'IMAGEN '],
      ['00599', 'LA COLUMNA DE LEO', 'LEÓN DE GREIFF', 'AUTORES ANTIOQUEÑOS', 'LITERATURA COLOMBIANA', 'LEIDO ', 'CABALLITOS', '', '30000', '1', ''],
    ];
    const icaroRows = [
      ['ISBN', 'AÑO', 'CATEGORIA', 'NOMBRE LIBRO', 'AUTOR', 'EDITORIAL', 'CANTIDAD', 'PVP', 'link imagen'],
      ['9781234567890', '', 'ADMINISTRACION', 'Mi libro', 'Autor X', 'Editorial Y', '3', '12000', ''],
    ];
    const sigloRows = [
      ['ISBN', 'CODIGO', 'TITULO', 'AUTOR', 'EDITORIAL', 'BODEGA', 'PRECIO', 'LINK_IMAGEN', 'RESEÑA'],
      ['9781234567890', 'A-100', 'Libro del siglo', 'Autor Z', 'Editorial W', '11', '15000', '', ''],
    ];

    expect(detectCatalogKey(caballitosRows)).toBe('caballitos');
    expect(detectCatalogKey(icaroRows)).toBe('icaro');
    expect(detectCatalogKey(sigloRows)).toBe('siglo');
    expect(detectCatalogKey([['COL1', 'COL2']])).toBeNull();

    const caballitosAsIcaro = validateCatalogSchema(caballitosRows, 'icaro');
    expect(caballitosAsIcaro.valid).toBe(false);
    expect(caballitosAsIcaro.suggestedCatalog).toBe('caballitos');
    expect(caballitosAsIcaro.errors[0]).toContain('¿Quieres decir Caballitos?');

    const icaroAsCaballitos = validateCatalogSchema(icaroRows, 'caballitos');
    expect(icaroAsCaballitos.valid).toBe(false);
    expect(icaroAsCaballitos.suggestedCatalog).toBe('icaro');
    expect(icaroAsCaballitos.errors[0]).toContain('¿Quieres decir Icaro?');

    const sigloAsIcaro = validateCatalogSchema(sigloRows, 'icaro');
    expect(sigloAsIcaro.valid).toBe(false);
    expect(sigloAsIcaro.suggestedCatalog).toBe('siglo');
    expect(sigloAsIcaro.errors[0]).toContain('¿Quieres decir Siglo?');
  });
});

describe('catalog conversion', () => {
  it('builds Icaro CSV rows for a valid workbook', () => {
    const wb = XLSX.utils.book_new();
    const rows = [
      ['ISBN', 'AÑO', 'CATEGORIA', 'NOMBRE LIBRO', 'AUTOR', 'EDITORIAL', 'CANTIDAD', 'PVP', 'link imagen'],
      ['9781234567890', '', 'ADMINISTRACION', 'Mi libro', 'Autor X', 'Editorial Y', '1', '12000', 'https://example.com/img.jpg'],
    ];
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, sheet, 'Catalogo');

    const result = buildCatalogCsv(wb, 'icaro');
    expect(result.count).toBe(1);
    expect(result.csvText).toContain('Handle,Title');
    expect(result.csvText).toContain('Mi libro');
    expect(result.csvText).toContain('\nmi-libro,');
    expect(result.csvText).toContain('ICARO-9781234567890');
    expect(result.csvText).not.toContain('ONLINE');
    expect(result.csvText).toContain('Procedencia,PROPIO,');
    expect(result.csvText).toContain(',ICARO,');
    expect(result.csvText).toContain('"Autor X, ADMINISTRACION, Editorial Y"');
  });

  it('builds Siglo CSV rows for a valid workbook', () => {
    const wb = XLSX.utils.book_new();
    const rows = [
      ['ISBN', 'CODIGO', 'TITULO', 'AUTOR', 'EDITORIAL', 'BODEGA', 'PRECIO', 'LINK_IMAGEN', 'RESEÑA'],
      ['9781234567890', 'A-100', 'Libro del siglo', 'Autor Z', 'Editorial W', '1', '15000', 'https://example.com/img.jpg', 'Revisión'],
    ];
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, sheet, 'Catalogo');

    const result = buildCatalogCsv(wb, 'siglo');
    expect(result.count).toBe(1);
    expect(result.csvText).toContain('SIGLO');
    expect(result.csvText).toContain('Libro del siglo');
    expect(result.csvText).toContain('Procedencia,PROPIO,');
    expect(result.csvText).toContain(',SIGLO,');
  });

  it('builds Caballitos CSV rows for a valid workbook matching dump structure', () => {
    const wb = XLSX.utils.book_new();
    const rows = [
      ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL  ', 'CATEGORIA', 'ESTADO', 'PROVEEDOR', 'COSTO', 'PVP', 'CANTIDAD', 'IMAGEN '],
      ['00599', 'LA COLUMNA DE LEO', 'LEÓN DE GREIFF', 'AUTORES ANTIOQUEÑOS', 'LITERATURA COLOMBIANA', 'LEIDO ', 'CABALLITOS', '', '30000', '0', ''],
      ['00608', 'VENTARRÓN', 'JOSÉ RESTREPO JARAMILLO', 'AUTORES ANTIOQUEÑOS', 'LITERATURA COLOMBIANA', 'LEÍDO', 'CABALLITOS', '15000', '25000', '2', 'https://example.com/ventarron.jpg'],
    ];
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, sheet, 'Catalogo');

    const defaultResult = buildCatalogCsv(wb, 'caballitos');
    expect(defaultResult.fileName).toBe('caballitos_import.csv');
    expect(defaultResult.count).toBe(1);
    expect(defaultResult.csvText).not.toContain('LA COLUMNA DE LEO');
    expect(defaultResult.csvText).toContain('\nventarron,VENTARRÓN,');
    expect(defaultResult.csvText).toContain('CABALLITOS-00608');
    expect(defaultResult.csvText).toContain('Procedencia,PROPIO,');
    expect(defaultResult.csvText).toContain(',CABALLITOS,');
    expect(defaultResult.csvText).toContain('"JOSÉ RESTREPO JARAMILLO, LITERATURA COLOMBIANA, LEÍDO"');
    expect(defaultResult.csvText).toContain(',25000.00,');
    expect(defaultResult.csvText).toContain(',15000.00,active\n');
    expect(defaultResult.csvText).toContain('https://example.com/ventarron.jpg,1,VENTARRÓN');

    const includeZeroResult = buildCatalogCsv(wb, 'caballitos', { skipThreshold: 0 });
    expect(includeZeroResult.count).toBe(2);
    expect(includeZeroResult.csvText).toContain('\nla-columna-de-leo,LA COLUMNA DE LEO,');
    expect(includeZeroResult.csvText).toContain('CABALLITOS-00599');
    expect(includeZeroResult.csvText).toContain('"LEÓN DE GREIFF, LITERATURA COLOMBIANA, LEÍDO"');
    expect(includeZeroResult.csvText).toContain(',30000.00,');

    const parsedBooks = catalogs.caballitos.readCatalog(rows);
    const convertedRow = catalogs.caballitos.convertRow(parsedBooks[0], new Set(), new Set());
    expect(convertedRow['Leído (product.metafields.book.read)']).toBe('true');
    expect(convertedRow['Proveedor (product.metafields.book.vendor)']).toBe('CABALLITOS');
    expect(convertedRow['Editorial (product.metafields.book.publisher)']).toBe('AUTORES ANTIOQUEÑOS');
    expect(convertedRow['Image Src']).toBe(DEFAULT_IMAGE_SRC);
    expect(convertedRow['Image Position']).toBe(1);
    expect(IMAGE_POSITION).toBe(1);
  });

  it('uses custom defaultImageSrc when book image is empty and keeps Image Position as 1', () => {
    const wb = XLSX.utils.book_new();
    const rows = [
      ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL', 'CATEGORIA', 'ESTADO', 'PROVEEDOR', 'COSTO', 'PVP', 'CANTIDAD', 'IMAGEN'],
      ['00800', 'SIN IMAGEN', 'AUTOR X', 'EDITORIAL Y', 'NOVELA', 'NUEVO', 'CABALLITOS', '', '30000', '1', ''],
      ['00801', 'CON IMAGEN', 'AUTOR X', 'EDITORIAL Y', 'NOVELA', 'NUEVO', 'CABALLITOS', '', '30000', '1', 'https://example.com/book.jpg'],
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Catalogo');

    const defaultRes = buildCatalogCsv(wb, 'caballitos');
    expect(defaultRes.csvText).toContain(`${DEFAULT_IMAGE_SRC},1,SIN IMAGEN`);
    expect(defaultRes.csvText).toContain('https://example.com/book.jpg,1,CON IMAGEN');

    const customUrl = 'https://example.com/custom-logo.png';
    const customRes = buildCatalogCsv(wb, 'caballitos', { defaultImageSrc: customUrl });
    expect(customRes.csvText).toContain(`${customUrl},1,SIN IMAGEN`);
    expect(customRes.csvText).toContain('https://example.com/book.jpg,1,CON IMAGEN');
  });

  it('uses PROVEEDOR column for vendor, SKU, handle, origin, and metafield in Caballitos catalog', () => {
    const wb = XLSX.utils.book_new();
    const rows = [
      ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL', 'CATEGORIA', 'ESTADO', 'PROVEEDOR', 'COSTO', 'PVP', 'CANTIDAD', 'IMAGEN'],
      ['00700', 'EL CORONEL', 'GARCÍA MÁRQUEZ', 'NORMA', 'NOVELA', 'NUEVO', 'PLANETA', '20000', '45000', '3', ''],
      ['00701', 'OTRO LIBRO', 'AUTOR Y', 'EDITORIAL Z', 'POESÍA', 'LEIDO', 'Editorial Ábaco', '10000', '20000', '1', ''],
      ['00702', 'SIN PROVEEDOR', 'AUTOR W', 'EDITORIAL Q', 'ENSAYO', 'NUEVO', '', '10000', '20000', '1', ''],
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Catalogo');

    const ownResult = buildCatalogCsv(wb, 'caballitos');
    expect(ownResult.csvText).toContain(',PLANETA,');
    expect(ownResult.csvText).toContain('PLANETA-00700');
    expect(ownResult.csvText).toContain(',Editorial Ábaco,');
    expect(ownResult.csvText).toContain('EDITORIAL-ABACO-00701');
    expect(ownResult.csvText).toContain(',CABALLITOS,');
    expect(ownResult.csvText).toContain('CABALLITOS-00702');

    const consignmentResult = buildCatalogCsv(wb, 'caballitos', { consignmentType: 'consignment' });
    expect(consignmentResult.csvText).toContain('\nel-coronel-planeta-consig,');
    expect(consignmentResult.csvText).toContain('PLANETA-00700-CONSIG');
    expect(consignmentResult.csvText).toContain('Procedencia,CONSIGNACION PLANETA,');
    expect(consignmentResult.csvText).toContain(',PLANETA-CONSIGNACION,');
    expect(consignmentResult.csvText).toContain('\notro-libro-editorial-abaco-consig,');
    expect(consignmentResult.csvText).toContain('EDITORIAL-ABACO-00701-CONSIG');

    const virtualResult = buildCatalogCsv(wb, 'caballitos', { consignmentType: 'virtual' });
    expect(virtualResult.csvText).toContain('\nel-coronel-planeta-consig-virtual,');
    expect(virtualResult.csvText).toContain('PLANETA-00700-CONSIG-VIRTUAL');
    expect(virtualResult.csvText).toContain('Procedencia,CONSIGNACION PLANETA VIRTUAL,');
    expect(virtualResult.csvText).toContain(',PLANETA-CONSIGNACION-VIRTUAL,');

    const parsedBooks = catalogs.caballitos.readCatalog(rows);
    const convertedPlaneta = catalogs.caballitos.convertRow(parsedBooks[0], new Set(), new Set());
    expect(convertedPlaneta['Proveedor (product.metafields.book.vendor)']).toBe('PLANETA');
    const convertedFallback = catalogs.caballitos.convertRow(parsedBooks[2], new Set(), new Set());
    expect(convertedFallback['Proveedor (product.metafields.book.vendor)']).toBe('CABALLITOS');
  });

  it.each([
    ['icaro', 'ICARO', 'ICARO-9781234567890-CONSIG', 'ICARO-9781234567890-CONSIG-VIRTUAL', 'mi-libro-icaro-consig', 'mi-libro-icaro-consig-virtual'],
    ['siglo', 'SIGLO', 'SIGLO-9781234567890-CONSIG', 'SIGLO-9781234567890-CONSIG-VIRTUAL', 'libro-del-siglo-siglo-consig', 'libro-del-siglo-siglo-consig-virtual'],
    ['caballitos', 'CABALLITOS', 'CABALLITOS-00599-CONSIG', 'CABALLITOS-00599-CONSIG-VIRTUAL', 'la-columna-de-leo-caballitos-consig', 'la-columna-de-leo-caballitos-consig-virtual'],
  ])('uses the selected consignment SKU, handle, and origin for %s', (catalogKey, vendor, consignmentSku, virtualSku, consignmentHandle, virtualHandle) => {
    const wb = XLSX.utils.book_new();
    const rowsByCatalog = {
      icaro: [
        ['ISBN', 'AÑO', 'CATEGORIA', 'NOMBRE LIBRO', 'AUTOR', 'EDITORIAL', 'CANTIDAD', 'PVP', 'link imagen'],
        ['9781234567890', '', 'ADMINISTRACION', 'Mi libro', 'Autor X', 'Editorial Y', '1', '12000', ''],
      ],
      siglo: [
        ['ISBN', 'CODIGO', 'TITULO', 'AUTOR', 'EDITORIAL', 'BODEGA', 'PRECIO', 'LINK_IMAGEN', 'RESEÑA'],
        ['9781234567890', 'A-100', 'Libro del siglo', 'Autor Z', 'Editorial W', '1', '15000', '', ''],
      ],
      caballitos: [
        ['ISBN', 'TITULO', 'AUTOR', 'EDITORIAL  ', 'CATEGORIA', 'ESTADO', 'PROVEEDOR', 'COSTO', 'PVP', 'CANTIDAD', 'IMAGEN '],
        ['00599', 'LA COLUMNA DE LEO', 'LEÓN DE GREIFF', 'AUTORES ANTIOQUEÑOS', 'LITERATURA COLOMBIANA', 'LEIDO ', 'CABALLITOS', '', '30000', '1', ''],
      ],
    };
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rowsByCatalog[catalogKey]), 'Catalogo');

    const consignmentResult = buildCatalogCsv(wb, catalogKey, { consignmentType: 'consignment' });
    const virtualResult = buildCatalogCsv(wb, catalogKey, { consignmentType: 'virtual' });
    const draftResult = buildCatalogCsv(wb, catalogKey, { status: 'draft' });

    expect(consignmentResult.csvText).toContain(consignmentSku);
    expect(virtualResult.csvText).toContain(virtualSku);
    expect(consignmentResult.csvText).toContain(',active\n');
    expect(draftResult.csvText).toContain(',draft\n');
    expect(consignmentResult.csvText).toContain(`\n${consignmentHandle},`);
    expect(virtualResult.csvText).toContain(`\n${virtualHandle},`);
    expect(consignmentResult.csvText).toContain(`Procedencia,CONSIGNACION ${vendor},`);
    expect(virtualResult.csvText).toContain(`Procedencia,CONSIGNACION ${vendor} VIRTUAL,`);
    expect(consignmentResult.csvText).toContain(`,${vendor}-CONSIGNACION,`);
    expect(virtualResult.csvText).toContain(`,${vendor}-CONSIGNACION-VIRTUAL,`);
  });

  it('skips rows when the quantity is zero or smaller than the configured threshold', () => {
    const wb = XLSX.utils.book_new();
    const rows = [
      ['ISBN', 'AÑO', 'CATEGORIA', 'NOMBRE LIBRO', 'AUTOR', 'EDITORIAL', 'CANTIDAD', 'PVP', 'link imagen'],
      ['9781234567890', '', 'ADMINISTRACION', 'Libro con 0', 'Autor X', 'Editorial Y', '0', '12000', 'https://example.com/img.jpg'],
      ['9781234567891', '', 'ADMINISTRACION', 'Libro con 3', 'Autor X', 'Editorial Y', '3', '12000', 'https://example.com/img.jpg'],
      ['9781234567892', '', 'ADMINISTRACION', 'Libro con 12', 'Autor X', 'Editorial Y', '12', '12000', 'https://example.com/img.jpg'],
    ];
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, sheet, 'Catalogo');

    const result = buildCatalogCsv(wb, 'icaro', { skipThreshold: 12 });
    expect(result.count).toBe(1);
    expect(result.csvText).toContain('Libro con 12');
    expect(result.csvText).not.toContain('Libro con 0');
    expect(result.csvText).not.toContain('Libro con 3');

    const includeAll = buildCatalogCsv(wb, 'icaro', { skipThreshold: 0 });
    expect(includeAll.count).toBe(3);

    const includeAllNegative = buildCatalogCsv(wb, 'icaro', { skipThreshold: -5 });
    expect(includeAllNegative.count).toBe(3);
  });

  it('exposes all catalog handlers', () => {
    expect(Object.keys(catalogs)).toEqual(['icaro', 'siglo', 'caballitos']);
  });
});
