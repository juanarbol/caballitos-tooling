import './style.css';
import * as XLSX from 'xlsx';
import { buildCatalogCsv, validateCatalogSchema, catalogs } from './catalogs';

const catalogSelect = document.getElementById('catalogSelect');
const skipThresholdInput = document.getElementById('skipThresholdInput');
const fileInput = document.getElementById('fileInput');
const convertBtn = document.getElementById('convertBtn');
const statusBox = document.getElementById('statusBox');
const statusBadge = document.getElementById('statusBadge');
const statusText = document.getElementById('statusText');
const confirmModal = document.getElementById('confirmModal');
const confirmCatalog = document.getElementById('confirmCatalog');
const confirmSkipThreshold = document.getElementById('confirmSkipThreshold');
const confirmConsignment = document.getElementById('confirmConsignment');
const confirmProductStatus = document.getElementById('confirmProductStatus');
const cancelConfirmBtn = document.getElementById('cancelConfirmBtn');
const acceptConfirmBtn = document.getElementById('acceptConfirmBtn');

const CONSIGNMENT_LABELS = {
  none: 'No',
  consignment: 'Es consignación',
  virtual: 'Consignación virtual',
};

const PRODUCT_STATUS_LABELS = {
  active: 'Activo',
  draft: 'Borrador',
};

function getSelectedRadioValue(name, fallback) {
  const selected = document.querySelector(`input[name="${name}"]:checked`);
  return selected ? selected.value : fallback;
}

function getConversionSettings() {
  const catalogKey = catalogSelect.value;
  const catalog = catalogs[catalogKey];
  const rawThreshold = String(skipThresholdInput.value || '').trim();
  const skipThreshold = /^-?\d+(\.\d+)?$/.test(rawThreshold) ? Number(rawThreshold) : 1;
  const consignmentType = getSelectedRadioValue('consignmentType', 'virtual');
  const status = getSelectedRadioValue('productStatus', 'draft');

  return { catalogKey, catalog, skipThreshold, consignmentType, status };
}

function hideStatus() {
  statusBox.classList.add('hidden');
}

function renderStatusMessage(text, boldTerm) {
  statusText.textContent = '';
  if (!boldTerm) {
    statusText.textContent = text;
    return;
  }

  const parts = text.split(boldTerm);
  parts.forEach((part, index) => {
    if (part) {
      statusText.appendChild(document.createTextNode(part));
    }
    if (index < parts.length - 1) {
      const strong = document.createElement('strong');
      strong.className = 'font-bold';
      strong.textContent = boldTerm;
      statusText.appendChild(strong);
    }
  });
}

function showStatus(type, badgeLabel, message, boldTerm = null) {
  if (type === 'success') {
    statusBox.className = 'mt-6 rounded-xl border border-emerald-200 bg-emerald-50 p-4 text-sm text-emerald-900';
    statusBadge.className = 'rounded-full bg-emerald-100 px-2.5 py-1 text-xs font-semibold text-emerald-700';
    statusText.className = 'mt-2 text-emerald-800';
  } else {
    statusBox.className = 'mt-6 rounded-xl border border-red-200 bg-red-50 p-4 text-sm text-red-900';
    statusBadge.className = 'rounded-full bg-red-100 px-2.5 py-1 text-xs font-semibold text-red-700';
    statusText.className = 'mt-2 text-red-800';
  }

  statusBadge.textContent = badgeLabel;
  renderStatusMessage(message, boldTerm);
}

function openConfirmModal(settings) {
  confirmCatalog.textContent = settings.catalog.label;
  confirmSkipThreshold.textContent = settings.skipThreshold <= 0
    ? 'No se omitirá ningún libro'
    : `Menor que ${settings.skipThreshold}`;
  confirmConsignment.textContent = CONSIGNMENT_LABELS[settings.consignmentType] || settings.consignmentType;
  confirmProductStatus.textContent = PRODUCT_STATUS_LABELS[settings.status] || settings.status;

  confirmModal.classList.remove('hidden');
  confirmModal.classList.add('flex');
  acceptConfirmBtn.focus();
}

function closeConfirmModal() {
  confirmModal.classList.add('hidden');
  confirmModal.classList.remove('flex');
}

function triggerDownload(csvText, fileName = 'import.csv') {
  const blob = new Blob([csvText], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
}

function onConvertClick() {
  const file = fileInput.files[0];
  if (!file) {
    showStatus('error', 'Archivo faltante', 'Por favor elige un archivo Excel antes de convertir.');
    return;
  }

  hideStatus();
  openConfirmModal(getConversionSettings());
}

async function runConversion() {
  const file = fileInput.files[0];
  if (!file) {
    closeConfirmModal();
    showStatus('error', 'Archivo faltante', 'Por favor elige un archivo Excel antes de convertir.');
    return;
  }

  const { catalogKey, catalog, skipThreshold, consignmentType, status } = getConversionSettings();

  closeConfirmModal();
  hideStatus();
  convertBtn.disabled = true;
  convertBtn.textContent = 'Convirtiendo...';

  try {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array' });
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { header: 1, defval: '' });

    const schema = validateCatalogSchema(rows, catalogKey);
    if (!schema.valid) {
      const error = new Error(schema.errors.join('; '));
      error.suggestedVendor = schema.suggestedCatalog ? catalogs[schema.suggestedCatalog].label : null;
      throw error;
    }

    const { csvText, fileName, count } = buildCatalogCsv(workbook, catalogKey, {
      skipThreshold,
      consignmentType,
      status,
    });
    triggerDownload(csvText, fileName);

    showStatus('success', 'Listo', `Se convirtieron ${count} productos de ${catalog.label} y se descargó el CSV.`);
  } catch (error) {
    console.error(error);
    showStatus(
      'error',
      'Error',
      error.message || 'No se pudo procesar el archivo. Por favor sube un archivo Excel válido.',
      error.suggestedVendor,
    );
  } finally {
    convertBtn.disabled = false;
    convertBtn.textContent = 'Convertir y descargar';
  }
}

fileInput.addEventListener('change', hideStatus);
convertBtn.addEventListener('click', onConvertClick);
cancelConfirmBtn.addEventListener('click', closeConfirmModal);
acceptConfirmBtn.addEventListener('click', runConversion);
confirmModal.addEventListener('click', (event) => {
  if (event.target === confirmModal) {
    closeConfirmModal();
  }
});
document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape' && !confirmModal.classList.contains('hidden')) {
    closeConfirmModal();
  }
});
