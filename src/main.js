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
const productCount = document.getElementById('productCount');

function getSelectedRadioValue(name, fallback) {
  const selected = document.querySelector(`input[name="${name}"]:checked`);
  return selected ? selected.value : fallback;
}

function hideStatus() {
  statusBox.classList.add('hidden');
}

function showStatus(type, badgeLabel, message) {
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
  statusText.textContent = message;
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

async function onConvertClick() {
  const file = fileInput.files[0];
  if (!file) {
    showStatus('error', 'Archivo faltante', 'Por favor elige un archivo Excel antes de convertir.');
    return;
  }

  const catalogKey = catalogSelect.value;
  const catalog = catalogs[catalogKey];

  hideStatus();
  convertBtn.disabled = true;
  convertBtn.textContent = 'Convirtiendo...';

  try {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array' });
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { header: 1, defval: '' });

    const schema = validateCatalogSchema(rows, catalogKey);
    if (!schema.valid) {
      throw new Error(schema.errors.join('; '));
    }

    const rawThreshold = String(skipThresholdInput.value || '').trim();
    const skipThreshold = /^\d+(\.\d+)?$/.test(rawThreshold) ? Number(rawThreshold) : 1;
    const consignmentType = getSelectedRadioValue('consignmentType', 'virtual');
    const status = getSelectedRadioValue('productStatus', 'draft');

    const { csvText, fileName, count } = buildCatalogCsv(workbook, catalogKey, {
      skipThreshold,
      consignmentType,
      status,
    });
    productCount.textContent = String(count);
    triggerDownload(csvText, fileName);

    showStatus('success', 'Listo', `Se convirtieron ${count} productos de ${catalog.label} y se descargó el CSV.`);
  } catch (error) {
    console.error(error);
    showStatus('error', 'Error', error.message || 'No se pudo procesar el archivo. Por favor sube un archivo Excel válido.');
  } finally {
    convertBtn.disabled = false;
    convertBtn.textContent = 'Convertir y descargar';
  }
}

fileInput.addEventListener('change', hideStatus);
convertBtn.addEventListener('click', onConvertClick);
