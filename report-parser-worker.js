importScripts('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js');

self.onmessage = event => {
  try {
    const { type, buffer, base64 } = event.data;
    let bytes = buffer;
    if (base64) {
      const binary = atob(base64);
      bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    }

    const rows = type === 'xlsx' ? parseXlsx(bytes) : parseCsv(bytes);
    self.postMessage({ rows });
  } catch (error) {
    self.postMessage({ error: error instanceof Error ? error.message : String(error) });
  }
};

function parseXlsx(bytes) {
  const workbook = XLSX.read(bytes, { type: 'array' });
  return XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { defval: '' });
}

function parseCsv(bytes) {
  const text = new TextDecoder('utf-8').decode(bytes);
  const sections = text.trim().split(/\n\n+/);
  const allRows = [];
  sections.forEach(section => {
    const workbook = XLSX.read(section, { type: 'string' });
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { defval: '' });
    rows.forEach(row => {
      const normalized = {};
      Object.keys(row).forEach(key => {
        if (/^part_id/i.test(key)) normalized['Part ID'] = String(row[key]).trim();
        if (/^qty/i.test(key)) normalized.Qty = Number(row[key]) || 0;
        if (/^user_def251/i.test(key)) normalized.Note = String(row[key]).trim();
        if (/^user_def3$/i.test(key)) normalized.Status = String(row[key]).trim();
      });
      normalized.AllText = Object.keys(row).map(key => String(row[key])).join(' | ').toLowerCase();
      if (normalized['Part ID']) allRows.push(normalized);
    });
  });
  return allRows;
}
