// 외부 라이브러리 없이 .xlsx를 만들고 읽는 최소 구현입니다.
// - buildTemplateXlsx(rows): 2차원 배열을 .xlsx(Blob)으로 만듭니다.
// - readXlsxRows(arrayBuffer): .xlsx 첫 번째 시트를 2차원 배열로 읽습니다.

const XLSX_TEXT = new TextEncoder();

// ── CRC32 ─────────────────────────────────────────
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

function crc32(bytes) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

function xmlEscape(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function colLetter(i) {
  let s = '';
  i += 1;
  while (i > 0) {
    const m = (i - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    i = Math.floor((i - 1) / 26);
  }
  return s;
}

// ── 쓰기 ──────────────────────────────────────────
function buildSheetXml(rows) {
  const maxCols = Math.max(1, ...rows.map(r => r.length));
  let xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
  xml += '<cols>' + Array.from({ length: maxCols }, (_, i) =>
    `<col min="${i + 1}" max="${i + 1}" width="${i === 1 ? 46 : 22}" customWidth="1"/>`).join('') + '</cols>';
  xml += '<sheetData>';
  rows.forEach((row, r) => {
    xml += `<row r="${r + 1}">`;
    row.forEach((val, c) => {
      if (val === '' || val === null || val === undefined) return;
      xml += `<c r="${colLetter(c)}${r + 1}" t="inlineStr"><is><t xml:space="preserve">${xmlEscape(val)}</t></is></c>`;
    });
    xml += '</row>';
  });
  xml += '</sheetData></worksheet>';
  return xml;
}

function buildZip(files) {
  const chunks = [];
  const central = [];
  let offset = 0;
  const u16 = (v) => [v & 0xFF, (v >>> 8) & 0xFF];
  const u32 = (v) => [v & 0xFF, (v >>> 8) & 0xFF, (v >>> 16) & 0xFF, (v >>> 24) & 0xFF];

  for (const f of files) {
    const name = XLSX_TEXT.encode(f.name);
    const data = XLSX_TEXT.encode(f.content);
    const crc = crc32(data);
    const local = new Uint8Array([
      ...u32(0x04034b50), ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0x21),
      ...u32(crc), ...u32(data.length), ...u32(data.length), ...u16(name.length), ...u16(0)
    ]);
    chunks.push(local, name, data);
    central.push({ name, crc, size: data.length, offset });
    offset += local.length + name.length + data.length;
  }

  const cdStart = offset;
  let cdSize = 0;
  for (const c of central) {
    const hdr = new Uint8Array([
      ...u32(0x02014b50), ...u16(20), ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0x21),
      ...u32(c.crc), ...u32(c.size), ...u32(c.size), ...u16(c.name.length), ...u16(0), ...u16(0),
      ...u16(0), ...u16(0), ...u32(0), ...u32(c.offset)
    ]);
    chunks.push(hdr, c.name);
    cdSize += hdr.length + c.name.length;
  }
  const eocd = new Uint8Array([
    ...u32(0x06054b50), ...u16(0), ...u16(0), ...u16(central.length), ...u16(central.length),
    ...u32(cdSize), ...u32(cdStart), ...u16(0)
  ]);
  chunks.push(eocd);

  return new Blob(chunks, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

function buildTemplateXlsx(rows) {
  const files = [
    {
      name: '[Content_Types].xml',
      content: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '</Types>'
    },
    {
      name: '_rels/.rels',
      content: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '</Relationships>'
    },
    {
      name: 'xl/workbook.xml',
      content: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="문항" sheetId="1" r:id="rId1"/></sheets></workbook>'
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '</Relationships>'
    },
    { name: 'xl/worksheets/sheet1.xml', content: buildSheetXml(rows) }
  ];
  return buildZip(files);
}

// ── 읽기 ──────────────────────────────────────────
async function inflateRaw(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

function listZipEntries(buf) {
  const view = new DataView(buf);
  let eocd = -1;
  for (let i = buf.byteLength - 22; i >= 0; i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('엑셀 파일 구조를 읽지 못했습니다.');
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  const entries = {};
  const dec = new TextDecoder();
  for (let i = 0; i < count; i++) {
    if (view.getUint32(p, true) !== 0x02014b50) break;
    const method = view.getUint16(p + 10, true);
    const csize = view.getUint32(p + 20, true);
    const nlen = view.getUint16(p + 28, true);
    const xlen = view.getUint16(p + 30, true);
    const clen = view.getUint16(p + 32, true);
    const lho = view.getUint32(p + 42, true);
    const name = dec.decode(new Uint8Array(buf, p + 46, nlen));
    entries[name] = { method, csize, lho };
    p += 46 + nlen + xlen + clen;
  }
  return { view, entries };
}

async function readZipFile(buf, entries, view, name) {
  const e = entries[name];
  if (!e) return null;
  const nlen = view.getUint16(e.lho + 26, true);
  const xlen = view.getUint16(e.lho + 28, true);
  const start = e.lho + 30 + nlen + xlen;
  const raw = new Uint8Array(buf, start, e.csize);
  const bytes = e.method === 0 ? raw : await inflateRaw(raw);
  return new TextDecoder().decode(bytes);
}

function parseCellRef(ref) {
  const m = ref.match(/^([A-Z]+)/);
  let n = 0;
  for (const ch of m[1]) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

async function readXlsxRows(arrayBuffer) {
  const { view, entries } = listZipEntries(arrayBuffer);
  const sheetName = entries['xl/worksheets/sheet1.xml'] ? 'xl/worksheets/sheet1.xml' : Object.keys(entries).find(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
  if (!sheetName) throw new Error('시트를 찾지 못했습니다.');

  // 공유 문자열 (Excel이 저장한 파일)
  const shared = [];
  const ssXml = await readZipFile(arrayBuffer, entries, view, 'xl/sharedStrings.xml');
  if (ssXml) {
    const doc = new DOMParser().parseFromString(ssXml, 'application/xml');
    for (const si of Array.from(doc.getElementsByTagName('si'))) {
      shared.push(Array.from(si.getElementsByTagName('t')).map(t => t.textContent).join(''));
    }
  }

  const sheetXml = await readZipFile(arrayBuffer, entries, view, sheetName);
  const doc = new DOMParser().parseFromString(sheetXml, 'application/xml');
  const rows = [];
  for (const rowEl of Array.from(doc.getElementsByTagName('row'))) {
    const rIdx = parseInt(rowEl.getAttribute('r'), 10) - 1;
    rows[rIdx] = rows[rIdx] || [];
    for (const c of Array.from(rowEl.getElementsByTagName('c'))) {
      const col = parseCellRef(c.getAttribute('r'));
      const type = c.getAttribute('t');
      let value = '';
      if (type === 's') {
        value = shared[parseInt(c.getElementsByTagName('v')[0].textContent, 10)] || '';
      } else if (type === 'inlineStr') {
        value = Array.from(c.getElementsByTagName('t')).map(t => t.textContent).join('');
      } else {
        const v = c.getElementsByTagName('v')[0];
        value = v ? v.textContent : '';
      }
      rows[rIdx][col] = value;
    }
  }
  return Array.from(rows, r => Array.from(r || [], v => (v === undefined ? '' : String(v).trim())));
}
