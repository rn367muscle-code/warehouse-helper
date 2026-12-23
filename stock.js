(() => {
  'use strict';

  const headers = [
    ['料件編號', '料號', '料件', '品號', '料件代碼', '產品編號', '料件號碼'],
    ['倉庫編號', '倉庫', '倉庫別', '倉別', '倉庫代號', '庫別'],
    ['儲位', '儲位編號', '儲位代號', '庫位', '儲位碼'],
    ['庫存數量', '庫存量', '數量', '帳面數量', '庫存數', '帳上數量', '系統帳上數']
  ];

  function normalize(value) {
    return String(value ?? '')
      .replace(/\u3000/g, ' ')
      .replace(/[！-～]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0))
      .trim().toUpperCase();
  }

  function headerName(value) {
    return normalize(value).replace(/[\s*:]/g, '')
      .replace(/^[([{<【〔「『〈《]+|[)\]}>】〕」』〉》]+$/g, '');
  }

  function detectEncoding(bytes) {
    if (bytes[0] === 0xFF && bytes[1] === 0xFE) return 'utf-16le';
    if (bytes[0] === 0xFE && bytes[1] === 0xFF) return 'utf-16be';
    if (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) return 'utf-8';

    // In BOM-less UTF-16, even the separators between Chinese fields have a NUL byte.
    const sample = bytes.subarray(0, 8192);
    let even = 0, odd = 0;
    for (let i = 0; i + 1 < sample.length; i += 2) {
      if (sample[i] === 0) even++;
      if (sample[i + 1] === 0) odd++;
    }
    if (odd >= 3 && odd > even * 2) return 'utf-16le';
    if (even >= 3 && even > odd * 2) return 'utf-16be';

    const prefix = new TextDecoder().decode(sample);
    const declared = prefix.match(/<\?xml\b[^>]*?\bencoding\s*=\s*["']?\s*([\w.-]+)/i)
      || prefix.match(/<meta\b[^>]*?\bcharset\s*=\s*["']?\s*([\w.-]+)/i);
    const label = declared?.[1].toLowerCase() || 'utf-8';
    return /^(?:(?:x-)?cp-?950|windows-?950|ms950|big-?5)$/.test(label) ? 'big5' : label;
  }

  function* decodeText(bytes) {
    const encoding = detectEncoding(bytes);
    const labels = encoding.startsWith('utf-16') ? [encoding] : [encoding, 'utf-8', 'big5'];
    for (const label of new Set(labels)) {
      // Try another decoding only if the previous one failed to produce a header.
      try {
        const decoder = new TextDecoder(label, { fatal: label !== 'big5' });
        const name = decoder.encoding === 'big5' ? 'Big5' : decoder.encoding.toUpperCase();
        yield { text: decoder.decode(bytes), encoding: name };
      } catch { /* Unknown declaration or invalid byte sequence. */ }
    }
  }

  function htmlTables(text) {
    if (!/<table\b/i.test(text)) text = '<table>' + text + '</table>';
    // Keep imported markup inert. Only cell text leaves the detached template.
    const doc = new DOMParser().parseFromString('<template>' + text + '</template>', 'text/html');
    const tables = doc.querySelector('template').content.querySelectorAll('table');
    return Array.from(tables, (table, i) => ({
      name: table.caption?.textContent.trim() || table.id || '表格 ' + (i + 1),
      data: Array.from(table.rows, row => Array.from(row.cells, cell => ({ v: cell.textContent })))
    })).sort((a, b) => b.data.length - a.data.length);
  }

  function framesetMessage(text) {
    // Excel may put the worksheet list inside conditional comments. Read the
    // references as text only, preferring workbook order over the visible frame.
    const meta = /<meta\b[^>]*\sname\s*=\s*["']Excel\s+Workbook\s+Frameset["']/i.test(text);
    let path, hasSource = false;
    for (const source of text.matchAll(/<x:WorksheetSource\b[^>]*?\shref\s*=\s*(?:"([^"]+)"|'([^']+)'|([^\s>]+))/gi)) {
      hasSource = true;
      const href = source.slice(1).find(Boolean).trim();
      if (href && !/(?:^|[\\/])tabstrip\.html?(?:[?#/]|$)/i.test(href)) {
        path = href;
        break;
      }
    }
    if (!path && (meta || hasSource || /<frameset\b/i.test(text))) {
      for (const frame of text.matchAll(/<frame\b[^>]*?\ssrc\s*=\s*(?:"([^"]+)"|'([^']+)'|([^\s>]+))/gi)) {
        const src = frame.slice(1).find(Boolean).trim();
        if (/(?:^|[\\/])sheet\d+\.html?(?:[?#/]|$)/i.test(src)) {
          path = src;
          break;
        }
      }
    }
    if (!path && !meta && !hasSource) return;
    path = (path || '').trim().split(/[?#]/)[0].replace(/\/$/, '').replace(/&amp;/gi, '&');
    try { path = decodeURIComponent(path); } catch { /* Keep literal percent signs. */ }
    path = path.replace(/\//g, '\\');
    const file = path.split('\\').pop() || 'sheet001.htm';
    return '這個 .xls 是 Excel 網頁格式的外殼，資料放在旁邊的 ' + (path || '.files 資料夾內') +
      '。請用 Excel 開啟後『另存新檔 → Excel 活頁簿 (.xlsx)』再匯入，或直接選擇 ' + file + '。';
  }

  function delimiter(text) {
    const sample = text.split(/\r\n?|\n/, 30).join('\n').replace(/"[^"]*"/g, '');
    if (sample.includes('\t')) return '\t';
    return sample.split(';').length > sample.split(',').length ? ';' : ',';
  }

  function delimitedRows(text, separator) {
    // Keep codes as strings, including leading zeros and date-like bin numbers.
    const data = [];
    let row = [], value = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (ch === '"' && quoted && text[i + 1] === '"') {
        value += '"';
        i++;
      } else if (ch === '"' && (quoted || !value)) {
        quoted = !quoted;
      } else if (!quoted && (ch === separator || ch === '\r' || ch === '\n')) {
        row.push({ v: value });
        value = '';
        if (ch !== separator) {
          data.push(row);
          row = [];
          if (ch === '\r' && text[i + 1] === '\n') i++;
        }
      } else {
        value += ch;
      }
    }
    if (row.length || value || (text && !/[\r\n]$/.test(text))) {
      row.push({ v: value });
      data.push(row);
    }
    return data;
  }

  function* workbooks(input, format) {
    const options = {
      type: typeof input === 'string' ? 'string' : 'array', raw: true, dense: true,
      cellFormula: false, cellHTML: false
    };
    for (const settings of [options, { ...options, codepage: 950 }]) {
      let book;
      try {
        book = XLSX.read(input, settings);
      } catch {
        continue;
      }
      const tables = book.SheetNames.map(name => {
        const sheet = book.Sheets[name];
        return { name, data: sheet?.['!data'] || [] };
      });
      yield { format, tables };
    }
  }

  function* readFile(bytes) {
    if (bytes[0] === 0x50 && bytes[1] === 0x4B) {
      yield* workbooks(bytes, 'XLSX');
    } else if (bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0) {
      yield* workbooks(bytes, 'BIFF');
    } else {
      for (const { text, encoding } of decodeText(bytes)) {
        const shell = framesetMessage(text);
        if (/^\s*<\?xml\b|urn:schemas-microsoft-com:office:spreadsheet/i.test(text)) {
          yield* workbooks(text.trimStart(), 'SpreadsheetML/' + encoding);
          if (!shell) continue;
        }
        if (shell || /<(?:table|html|tr)\b/i.test(text)) {
          // HTML parsers treat <noframes> as raw text. Inspect its fallback table too.
          const html = shell ? text.replace(/<\/?noframes\b[^>]*>/gi, '') : text;
          const tables = /<(?:table|tr)\b/i.test(html) ? htmlTables(html) : [];
          yield { format: 'HTML/' + encoding, tables, shell };
        } else {
          const separator = delimiter(text);
          const type = separator === '\t' ? 'TSV' : separator === ';' ? 'CSV（分號）' : 'CSV';
          const data = delimitedRows(text, separator);
          yield { format: type + '/' + encoding, tables: [{ name: '文字檔', data }] };
        }
      }
    }
  }

  function code(cell) {
    if (!cell || cell.t === 'e') return '';
    // Use Excel's display format for numeric codes, including leading zeros.
    return normalize(cell.t === 'n' ? XLSX.utils.format_cell(cell) : cell.v);
  }

  function quantity(cell) {
    if (!cell || cell.t === 'e') return NaN;
    const text = normalize(cell.v);
    if (!/^[+-]?(?:(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d*)?|\.\d+)$/.test(text)) return NaN;
    // Shift the decimal point before converting, so 0.5005 rounds to 0.501.
    const scaled = Number(text.replace(/,/g, '') + 'e3');
    const units = Math.round(Math.abs(scaled));
    if (!Number.isSafeInteger(units)) return NaN;
    return units && scaled < 0 ? -units / 1000 : units / 1000;
  }

  function findHeader(data) {
    for (let i = 0; i < Math.min(data.length, 30); i++) {
      if (!data[i]) continue;
      const names = data[i].map(cell => headerName(cell?.v));
      const cols = headers.map(aliases => {
        const exact = names.indexOf(aliases[0]);
        return exact >= 0 ? exact : names.findIndex(name => aliases.includes(name));
      });
      if (!cols.includes(-1) && new Set(cols).size === headers.length) {
        return { data, start: i + 1, cols };
      }
    }
  }

  function headerless(data) {
    // Never skip an unknown title/header to infer the column order from a later row.
    const start = data.findIndex(row => row?.some(cell => normalize(cell?.v)));
    const row = data[start];
    if (row?.length !== 4 || data.some(r => r?.length > 4)) return;
    // A report title can also end in a number, e.g. a page number or YYYYMMDD.
    const metadata = /報表|清單|明細表|標題|列印|製表|印表|日期|時間|頁次|頁碼|頁數|第\d+頁|^(?:合計|總計|小計)$/;
    const names = row.map(cell => headerName(cell?.v));
    if (names.some(name => metadata.test(name) || headers.some(group => group.includes(name)))) return;
    if (code(row[0]) && Number.isFinite(quantity(row[3]))) {
      return { data, start, cols: [0, 1, 2, 3], inferred: true };
    }
  }

  function findTable(bytes, filename) {
    let first, shell;
    for (const attempt of readFile(bytes)) {
      first ??= attempt;
      shell ??= attempt.shell;
      for (const { data } of attempt.tables) {
        const match = findHeader(data);
        if (match) return match;
      }
    }
    if (!first) throw new Error('無法讀取試算表，請確認檔案完整且未加密。');
    if (shell) throw new Error(shell);
    // Only use the original decoding for diagnostics and headerless data.
    for (const { data } of first.tables) {
      const fallback = headerless(data);
      if (fallback) return fallback;
    }
    const error = new Error('讀不到欄位，請拍下這個畫面給我');
    error.diagnostic = {
      filename, size: bytes.byteLength, format: first.format,
      sheets: first.tables.map(({ name, data }) => ({
        name, rowCount: data.length,
        rows: Array.from(data.slice(0, 3), row => (row || []).map(cell => cell?.v ?? '').join(' | '))
      }))
    };
    throw error;
  }

  function parse(bytes, filename) {
    if (!/\.(?:xlsx?|csv|txt|html?)$/i.test(filename)) throw new Error('請選擇 .xls、.xlsx、.csv、.txt、.htm 或 .html 檔案。');
    if (!bytes.byteLength) throw new Error('檔案是空的，請重新選擇。');
    if (bytes instanceof ArrayBuffer) bytes = new Uint8Array(bytes);
    const { data, start, cols, inferred } = findTable(bytes, filename);
    const [p, w, l, q] = cols;
    const rows = [];
    const warnings = [];
    if (inferred) warnings.push('欄名不完整，已依 A～D 欄順序讀取料件編號、倉庫編號、儲位、庫存數量，請核對清單。');
    let skipped = 0;
    for (let i = start; i < data.length; i++) {
      const row = data[i];
      if (!row || !cols.some(c => normalize(row[c]?.v))) continue;
      const part = code(row[p]);
      const warehouse = code(row[w]);
      const location = code(row[l]);
      const qty = quantity(row[q]);
      if (!part || !Number.isFinite(qty)) {
        skipped++;
        continue;
      }
      rows.push({ part, warehouse, location, qty });
    }
    if (!rows.length) throw new Error('沒有可匯入的庫存資料，請檢查料號及庫存數量。');
    if (skipped) warnings.push(`已略過 ${skipped} 筆缺少料號或庫存數量無效的資料。`);
    return { rows, warnings };
  }

  globalThis.StockImport = { parse, normalize };
})();
