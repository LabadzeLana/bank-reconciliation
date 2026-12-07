(() => {
  'use strict';

  const SOURCES = ['bank', 'book'];
  const SOURCE_LABELS = {
    bank: 'საბანკო ამონაწერი',
    book: 'საბუღალტრო ექსპორტი',
  };

  const CATEGORY_META = {
    bank_only: { label: 'მხოლოდ ბანკში', badge: 'badge-bank' },
    book_only: { label: 'მხოლოდ ბუღალტერიაში', badge: 'badge-book' },
    amount: { label: 'თანხის სხვაობა', badge: 'badge-amount' },
    sign: { label: 'მიმართულების შეცდომა', badge: 'badge-sign' },
    dup_book: { label: 'დუბლიკატი (ბუღალტერია)', badge: 'badge-dup' },
    dup_bank: { label: 'დუბლიკატი (ბანკი)', badge: 'badge-dup' },
  };

  const state = {
    bank: null,
    book: null,
    results: null,
    activeFilter: 'all',
  };

  const $ = (id) => document.getElementById(id);

  // ---------- Formatting & Escaping ----------

  function escapeHtml(val) {
    return String(val ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatMoney(n) {
    if (!Number.isFinite(n)) return '—';
    const sign = n < 0 ? '−' : '';
    const abs = Math.abs(n);
    const parts = abs.toFixed(2).split('.');
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
    return `${sign}${parts.join('.')} ₾`;
  }

  function formatSignedMoney(n) {
    if (!Number.isFinite(n)) return '—';
    if (Math.abs(n) < 0.005) return '0.00 ₾';
    const prefix = n > 0 ? '+' : '−';
    const parts = Math.abs(n).toFixed(2).split('.');
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
    return `${prefix}${parts.join('.')} ₾`;
  }

  function formatDate(dayNum) {
    if (!Number.isFinite(dayNum)) return '—';
    const d = new Date(dayNum * 86400000);
    const dd = String(d.getUTCDate()).padStart(2, '0');
    const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
    const yyyy = d.getUTCFullYear();
    return `${dd}.${mm}.${yyyy}`;
  }

  function announce(msg) {
    const el = $('sr-status');
    if (el) el.textContent = msg;
  }

  // ---------- Parsing Helpers ----------

  function toDayNum(y, m, d) {
    if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return NaN;
    const dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) {
      return NaN;
    }
    return Math.floor(dt.getTime() / 86400000);
  }

  function parseDateValue(val) {
    if (val === null || val === undefined || val === '') return NaN;

    if (val instanceof Date && !Number.isNaN(val.getTime())) {
      return toDayNum(val.getFullYear(), val.getMonth() + 1, val.getDate());
    }

    if (typeof val === 'number' && Number.isFinite(val)) {
      if (val > 20000 && val < 90000 && window.XLSX && XLSX.SSF && XLSX.SSF.parse_date_code) {
        const parsed = XLSX.SSF.parse_date_code(val);
        if (parsed && parsed.y && parsed.m && parsed.d) {
          return toDayNum(parsed.y, parsed.m, parsed.d);
        }
      }
      return NaN;
    }

    const s = String(val).trim();
    if (!s) return NaN;

    // Numeric string that looks like an Excel serial date
    if (/^\d{5}(\.\d+)?$/.test(s)) {
      return parseDateValue(Number(s));
    }

    // YYYY-MM-DD or YYYY/MM/DD or YYYY.MM.DD
    let m = s.match(/^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})/);
    if (m) return toDayNum(Number(m[1]), Number(m[2]), Number(m[3]));

    // DD.MM.YYYY or DD/MM/YYYY or DD-MM-YYYY
    m = s.match(/^(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{2,4})/);
    if (m) {
      let y = Number(m[3]);
      if (y < 100) y += 2000;
      return toDayNum(y, Number(m[2]), Number(m[1]));
    }

    return NaN;
  }

  function parseAmount(val) {
    if (val === null || val === undefined || val === '') return NaN;
    if (typeof val === 'number') return Number.isFinite(val) ? val : NaN;

    let s = String(val).trim();
    if (!s) return NaN;

    let negative = false;
    if (/^\(.*\)$/.test(s)) {
      negative = true;
      s = s.slice(1, -1).trim();
    }

    // Remove currency symbols and spaces
    s = s.replace(/[₾$€£GELUSD\u00A0\s]/gi, '');
    s = s.replace(/−/g, '-');

    if (s.startsWith('-')) {
      negative = true;
      s = s.slice(1);
    } else if (s.startsWith('+')) {
      s = s.slice(1);
    }

    // Handle decimal comma vs thousand separators
    const hasComma = s.includes(',');
    const hasDot = s.includes('.');
    if (hasComma && hasDot) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
        s = s.replace(/\./g, '').replace(',', '.');
      } else {
        s = s.replace(/,/g, '');
      }
    } else if (hasComma) {
      const parts = s.split(',');
      if (parts.length === 2 && parts[1].length <= 2) {
        s = parts[0] + '.' + parts[1];
      } else {
        s = s.replace(/,/g, '');
      }
    }

    const num = Number(s);
    if (!Number.isFinite(num)) return NaN;
    return negative ? -Math.abs(num) : num;
  }

  function parseDirection(val) {
    const s = String(val ?? '').trim().toLowerCase();
    if (!s) return null;
    if (/შემოსავ|კრედიტ|ჩარიცხ|credit|income|\bin\b|\bcr\b|\+/.test(s)) return 'in';
    if (/გასავალ|დებეტ|ხარჯ|ჩამოჭრ|debit|expense|\bout\b|\bdr\b|^-|−/.test(s)) return 'out';
    return null;
  }

  function normalizeText(str) {
    return String(str ?? '')
      .toLowerCase()
      .replace(/შპს|ი\/მ|სს|llc|ltd|["'«»„“(),.:;№#\-_/]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function tokenize(str) {
    const norm = normalizeText(str);
    if (!norm) return [];
    return norm.split(' ').filter((w) => w.length >= 2);
  }

  function textSimilarity(a, b) {
    const ta = tokenize(a);
    const tb = tokenize(b);
    if (!ta.length || !tb.length) return 0;

    const setA = new Set(ta);
    const setB = new Set(tb);
    let overlap = 0;
    for (const w of setA) {
      if (setB.has(w)) overlap++;
    }
    const union = setA.size + setB.size - overlap;
    return union > 0 ? overlap / union : 0;
  }

  function recordText(rec) {
    return `${rec.counterparty || ''} ${rec.description || ''}`.trim();
  }

  // ---------- Workbook / Sheet Inspection ----------

  function detectHeaderRow(rows) {
    let bestIdx = 0;
    let bestScore = -1;
    const limit = Math.min(rows.length, 12);

    for (let i = 0; i < limit; i++) {
      const row = rows[i] || [];
      let strCells = 0;
      let keywordHits = 0;
      for (const cell of row) {
        const s = String(cell ?? '').trim().toLowerCase();
        if (!s) continue;
        if (typeof cell === 'string' && isNaN(Number(s))) strCells++;
        if (/თარიღ|თანხა|გასავალ|შემოსავალ|დებეტ|კრედიტ|კონტრაგენტ|დანიშნულ|შინაარს|date|amount|debit|credit/.test(s)) {
          keywordHits += 2;
        }
      }
      const score = strCells + keywordHits;
      if (score > bestScore && strCells >= 2) {
        bestScore = score;
        bestIdx = i;
      }
    }
    return bestIdx;
  }

  function detectColumns(headers) {
    const lower = headers.map((h) => String(h ?? '').trim().toLowerCase());
    const find = (re, exclude = []) => {
      for (let i = 0; i < lower.length; i++) {
        if (exclude.includes(i)) continue;
        if (re.test(lower[i])) return i;
      }
      return -1;
    };

    const date = find(/თარიღ|date/);
    const debit = find(/გასავალ|დებეტ|debit|ხარჯ|ჩამოჭრ/);
    const credit = find(/შემოსავალ|კრედიტ|credit|ჩარიცხ/, [debit]);
    const type = find(/ტიპ|მიმართულ|type|direction|დ\/კ|d\/c/);
    const amount = find(/თანხა|amount|sum|ჯამ/, [debit, credit]);
    const counterparty = find(/კონტრაგენტ|მხარე|counterpart|partner|მიმღებ|beneficiar/);
    const description = find(/დანიშნულ|შინაარს|აღწერ|description|detail|purpose|comment/);
    const doc = find(/დოკუმენტ|გატარების|№|doc|ref|number|ნომერ/, [date, amount, debit, credit]);

    let mode = 'signed';
    if (debit !== -1 && credit !== -1) {
      mode = 'two';
    } else if (amount !== -1 && type !== -1) {
      mode = 'type';
    } else if (amount !== -1) {
      mode = 'signed';
    } else if (debit !== -1 || credit !== -1) {
      mode = 'two';
    }

    return {
      mode,
      date,
      debit,
      credit,
      amount,
      type,
      counterparty,
      description,
      doc,
    };
  }

  function chooseBestSheet(wb) {
    let bestName = wb.SheetNames[0];
    let bestCount = -1;
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      const nonEmpty = rows.filter((r) => r && r.some((c) => String(c ?? '').trim() !== '')).length;
      const isInfo = /ინფორმაც|info|summary|შეჯამებ/i.test(name);
      const score = nonEmpty - (isInfo ? 1000 : 0);
      if (score > bestCount) {
        bestCount = score;
        bestName = name;
      }
    }
    return bestName;
  }

  function parseRecordsFromSource(srcState) {
    const { rawRows, headerRow, map } = srcState;
    const records = [];
    let skipped = 0;

    for (let r = headerRow + 1; r < rawRows.length; r++) {
      const row = rawRows[r] || [];
      if (!row.some((c) => String(c ?? '').trim() !== '')) continue;

      const day = map.date >= 0 ? parseDateValue(row[map.date]) : NaN;
      if (!Number.isFinite(day)) {
        skipped++;
        continue;
      }

      let dir = null;
      let amount = NaN;

      if (map.mode === 'two') {
        const deb = map.debit >= 0 ? parseAmount(row[map.debit]) : NaN;
        const cred = map.credit >= 0 ? parseAmount(row[map.credit]) : NaN;
        const hasDeb = Number.isFinite(deb) && Math.abs(deb) > 0.0001;
        const hasCred = Number.isFinite(cred) && Math.abs(cred) > 0.0001;
        if (hasDeb && !hasCred) {
          dir = 'out';
          amount = Math.abs(deb);
        } else if (hasCred && !hasDeb) {
          dir = 'in';
          amount = Math.abs(cred);
        } else if (hasDeb && hasCred) {
          const net = Math.abs(cred) - Math.abs(deb);
          dir = net >= 0 ? 'in' : 'out';
          amount = Math.abs(net);
        }
      } else if (map.mode === 'type') {
        const rawAmt = map.amount >= 0 ? parseAmount(row[map.amount]) : NaN;
        const rawDir = map.type >= 0 ? parseDirection(row[map.type]) : null;
        if (Number.isFinite(rawAmt) && Math.abs(rawAmt) > 0.0001) {
          amount = Math.abs(rawAmt);
          dir = rawDir || (rawAmt >= 0 ? 'in' : 'out');
        }
      } else {
        const rawAmt = map.amount >= 0 ? parseAmount(row[map.amount]) : NaN;
        if (Number.isFinite(rawAmt) && Math.abs(rawAmt) > 0.0001) {
          dir = rawAmt >= 0 ? 'in' : 'out';
          amount = Math.abs(rawAmt);
        }
      }

      if (!dir || !Number.isFinite(amount) || amount < 0.0001) {
        skipped++;
        continue;
      }

      const roundedAmt = Math.round(amount * 100) / 100;
      const signed = dir === 'in' ? roundedAmt : -roundedAmt;

      records.push({
        id: `${srcState.key}-${r}`,
        rowNum: r + 1,
        day,
        dateStr: formatDate(day),
        dir,
        amount: roundedAmt,
        signed,
        counterparty: map.counterparty >= 0 ? String(row[map.counterparty] ?? '').trim() : '',
        description: map.description >= 0 ? String(row[map.description] ?? '').trim() : '',
        doc: map.doc >= 0 ? String(row[map.doc] ?? '').trim() : '',
      });
    }

    return { records, skipped };
  }

  function isMappingValid(srcState) {
    if (!srcState || srcState.map.date < 0) return false;
    if (srcState.map.mode === 'two') {
      return srcState.map.debit >= 0 || srcState.map.credit >= 0;
    }
    if (srcState.map.mode === 'type') {
      return srcState.map.amount >= 0 && srcState.map.type >= 0;
    }
    return srcState.map.amount >= 0;
  }

  // ---------- Reconciliation Engine ----------

  function reconcile(bankRecords, bookRecords, tolDays, tolAmount) {
    const matchedBank = new Set();
    const matchedBook = new Set();
    const pairs = [];
    const discrepancies = [];

    // Pass 1: Match pairs with same direction, amount within tolAmount, date within tolDays
    const candidates = [];
    for (let bi = 0; bi < bankRecords.length; bi++) {
      const b = bankRecords[bi];
      for (let ki = 0; ki < bookRecords.length; ki++) {
        const k = bookRecords[ki];
        if (b.dir !== k.dir) continue;
        const amtDiff = Math.abs(b.amount - k.amount);
        if (amtDiff > tolAmount + 0.0001) continue;
        const dayDiff = Math.abs(b.day - k.day);
        if (dayDiff > tolDays) continue;

        const sim = textSimilarity(recordText(b), recordText(k));
        // Higher score = better match
        const score = (amtDiff === 0 ? 100 : 80 - amtDiff) - dayDiff * 5 + sim * 40;
        candidates.push({ bi, ki, amtDiff, dayDiff, sim, score });
      }
    }

    candidates.sort((a, b) => b.score - a.score);
    for (const c of candidates) {
      if (matchedBank.has(c.bi) || matchedBook.has(c.ki)) continue;
      matchedBank.add(c.bi);
      matchedBook.add(c.ki);
      pairs.push({
        bank: bankRecords[c.bi],
        book: bookRecords[c.ki],
        dayDiff: bankRecords[c.bi].day - bookRecords[c.ki].day,
        amtDiff: Math.round((bankRecords[c.bi].signed - bookRecords[c.ki].signed) * 100) / 100,
      });
    }

    // Pass 2: Opposite direction (sign error) among remaining unmatched
    const signCandidates = [];
    for (let bi = 0; bi < bankRecords.length; bi++) {
      if (matchedBank.has(bi)) continue;
      const b = bankRecords[bi];
      for (let ki = 0; ki < bookRecords.length; ki++) {
        if (matchedBook.has(ki)) continue;
        const k = bookRecords[ki];
        if (b.dir === k.dir) continue;
        const amtDiff = Math.abs(b.amount - k.amount);
        if (amtDiff > tolAmount + 0.0001) continue;
        const dayDiff = Math.abs(b.day - k.day);
        if (dayDiff > tolDays) continue;

        const sim = textSimilarity(recordText(b), recordText(k));
        if (sim >= 0.25 || dayDiff === 0) {
          signCandidates.push({ bi, ki, score: sim * 50 - dayDiff * 5 });
        }
      }
    }

    signCandidates.sort((a, b) => b.score - a.score);
    for (const c of signCandidates) {
      if (matchedBank.has(c.bi) || matchedBook.has(c.ki)) continue;
      matchedBank.add(c.bi);
      matchedBook.add(c.ki);
      const b = bankRecords[c.bi];
      const k = bookRecords[c.ki];
      discrepancies.push({
        category: 'sign',
        bank: b,
        book: k,
        impact: Math.round((b.signed - k.signed) * 100) / 100,
        note: `ბანკში: ${b.dir === 'in' ? 'შემოსავალი' : 'გასავალი'}, ბუღალტერიაში: ${k.dir === 'in' ? 'შემოსავალი' : 'გასავალი'}`,
      });
    }

    // Pass 3: Amount mismatch among remaining unmatched (same direction, close date, similar text)
    const amtCandidates = [];
    for (let bi = 0; bi < bankRecords.length; bi++) {
      if (matchedBank.has(bi)) continue;
      const b = bankRecords[bi];
      for (let ki = 0; ki < bookRecords.length; ki++) {
        if (matchedBook.has(ki)) continue;
        const k = bookRecords[ki];
        if (b.dir !== k.dir) continue;
        const dayDiff = Math.abs(b.day - k.day);
        if (dayDiff > tolDays) continue;

        const sim = textSimilarity(recordText(b), recordText(k));
        if (sim >= 0.35) {
          const relDiff = Math.abs(b.amount - k.amount) / Math.max(b.amount, k.amount, 1);
          amtCandidates.push({ bi, ki, sim, score: sim * 60 - dayDiff * 4 - relDiff * 15 });
        }
      }
    }

    amtCandidates.sort((a, b) => b.score - a.score);
    for (const c of amtCandidates) {
      if (matchedBank.has(c.bi) || matchedBook.has(c.ki)) continue;
      matchedBank.add(c.bi);
      matchedBook.add(c.ki);
      const b = bankRecords[c.bi];
      const k = bookRecords[c.ki];
      const diffAbs = Math.round((b.amount - k.amount) * 100) / 100;
      discrepancies.push({
        category: 'amount',
        bank: b,
        book: k,
        impact: Math.round((b.signed - k.signed) * 100) / 100,
        note: `სხვაობა: ${formatSignedMoney(diffAbs)} (ბანკი ${formatMoney(b.amount)} vs ბუღალტერია ${formatMoney(k.amount)})`,
      });
    }

    // Pass 4: Remaining unmatched -> check if duplicate of an already matched record, else bank_only / book_only
    for (let bi = 0; bi < bankRecords.length; bi++) {
      if (matchedBank.has(bi)) continue;
      const b = bankRecords[bi];
      const isDup = pairs.some(
        (p) =>
          p.bank.dir === b.dir &&
          Math.abs(p.bank.amount - b.amount) <= 0.005 &&
          textSimilarity(recordText(p.bank), recordText(b)) >= 0.5
      );
      discrepancies.push({
        category: isDup ? 'dup_bank' : 'bank_only',
        bank: b,
        book: null,
        impact: b.signed,
        note: isDup
          ? 'მსგავსი თანხა და დანიშნულება უკვე დაწყვილებულია ბანკში'
          : 'არ იძებნება საბუღალტრო ჩანაწერებში',
      });
    }

    for (let ki = 0; ki < bookRecords.length; ki++) {
      if (matchedBook.has(ki)) continue;
      const k = bookRecords[ki];
      const dupPair = pairs.find(
        (p) =>
          p.book.dir === k.dir &&
          Math.abs(p.book.amount - k.amount) <= 0.005 &&
          textSimilarity(recordText(p.book), recordText(k)) >= 0.5
      );
      discrepancies.push({
        category: dupPair ? 'dup_book' : 'book_only',
        bank: null,
        book: k,
        impact: Math.round(-k.signed * 100) / 100,
        note: dupPair
          ? `მსგავსი ჩანაწერი უკვე გატარებულია (${dupPair.book.dateStr}${dupPair.book.doc ? ', ' + dupPair.book.doc : ''})`
          : 'არ იძებნება საბანკო ამონაწერში',
      });
    }

    // Sort pairs & discrepancies chronologically
    pairs.sort((a, b) => a.bank.day - b.bank.day || a.bank.rowNum - b.bank.rowNum);
    discrepancies.sort((a, b) => {
      const da = (a.bank || a.book).day;
      const db = (b.bank || b.book).day;
      return da - db;
    });

    const bankNet = Math.round(bankRecords.reduce((s, r) => s + r.signed, 0) * 100) / 100;
    const bookNet = Math.round(bookRecords.reduce((s, r) => s + r.signed, 0) * 100) / 100;
    const netDiff = Math.round((bankNet - bookNet) * 100) / 100;
    const pairAmtDiff = Math.round(pairs.reduce((s, p) => s + p.amtDiff, 0) * 100) / 100;
    const explainedDiff = Math.round(
      (discrepancies.reduce((s, d) => s + d.impact, 0) + pairAmtDiff) * 100
    ) / 100;
    const balanced = Math.abs(netDiff - explainedDiff) < 0.01;
    const dateDiffPairs = pairs.filter((p) => p.dayDiff !== 0).length;

    return {
      bankCount: bankRecords.length,
      bookCount: bookRecords.length,
      bankNet,
      bookNet,
      netDiff,
      explainedDiff,
      balanced,
      dateDiffPairs,
      pairs,
      discrepancies,
    };
  }

  // ---------- File Loading UI ----------

  function showFileError(key, msg) {
    const errEl = $(`error-${key}`);
    if (!errEl) return;
    if (msg) {
      errEl.textContent = msg;
      errEl.hidden = false;
    } else {
      errEl.textContent = '';
      errEl.hidden = true;
    }
  }

  async function handleFile(key, file) {
    showFileError(key, '');
    if (!file) return;

    if (!window.XLSX) {
      showFileError(key, 'Excel ბიბლიოთეკა ვერ ჩაიტვირთა. განაახლეთ გვერდი.');
      return;
    }

    const ext = (file.name.split('.').pop() || '').toLowerCase();
    if (!['xlsx', 'xls', 'csv'].includes(ext)) {
      showFileError(key, 'მხარდაჭერილია მხოლოდ .xlsx, .xls ან .csv ფაილები.');
      return;
    }

    try {
      let wb;
      if (ext === 'csv') {
        const text = await file.text();
        wb = XLSX.read(text, { type: 'string' });
      } else {
        const buf = await file.arrayBuffer();
        wb = XLSX.read(buf, { type: 'array', cellDates: false });
      }

      if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) {
        showFileError(key, 'ფაილში ფურცლები ვერ მოიძებნა.');
        return;
      }

      const activeSheet = chooseBestSheet(wb);
      state[key] = {
        key,
        fileName: file.name,
        workbook: wb,
        sheetName: activeSheet,
        rawRows: [],
        headerRow: 0,
        headers: [],
        map: null,
        parsed: { records: [], skipped: 0 },
      };

      loadSheet(key, activeSheet);
      renderLoadedFile(key);
      renderMappingSection();
      updateCompareButton();
      hideResults();
      announce(`${SOURCE_LABELS[key]} აიტვირთა: ${file.name}`);
    } catch (err) {
      console.error(err);
      showFileError(key, 'ფაილის წაკითხვა ვერ მოხერხდა. შეამოწმეთ ფაილის ფორმატი.');
    }
  }

  function loadSheet(key, sheetName) {
    const src = state[key];
    src.sheetName = sheetName;
    const sheet = src.workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    src.rawRows = rows;
    src.headerRow = detectHeaderRow(rows);
    const rawHeader = rows[src.headerRow] || [];
    src.headers = rawHeader.map((h, i) => {
      const s = String(h ?? '').trim();
      return s || `სვეტი ${i + 1}`;
    });
    src.map = detectColumns(src.headers);
    src.parsed = parseRecordsFromSource(src);
  }

  function renderLoadedFile(key) {
    const src = state[key];
    const drop = $(`drop-${key}`);
    const loaded = $(`loaded-${key}`);
    const nameEl = $(`name-${key}`);
    const sheetField = $(`sheet-field-${key}`);
    const sheetSelect = $(`sheet-${key}`);

    if (!src) {
      drop.hidden = false;
      loaded.hidden = true;
      sheetField.hidden = true;
      return;
    }

    drop.hidden = true;
    loaded.hidden = false;
    nameEl.textContent = src.fileName;
    nameEl.title = src.fileName;

    if (src.workbook.SheetNames.length > 1) {
      sheetField.hidden = false;
      sheetSelect.innerHTML = src.workbook.SheetNames.map(
        (n) => `<option value="${escapeHtml(n)}"${n === src.sheetName ? ' selected' : ''}>${escapeHtml(n)}</option>`
      ).join('');
    } else {
      sheetField.hidden = true;
    }
  }

  // ---------- Column Mapping UI ----------

  function buildOptions(headers, selectedIdx, optional) {
    let html = optional
      ? `<option value="-1"${selectedIdx < 0 ? ' selected' : ''}>— არ არის —</option>`
      : `<option value="-1"${selectedIdx < 0 ? ' selected' : ''}>აირჩიეთ სვეტი...</option>`;
    headers.forEach((h, idx) => {
      html += `<option value="${idx}"${idx === selectedIdx ? ' selected' : ''}>${escapeHtml(h)}</option>`;
    });
    return html;
  }

  function renderMappingCard(key) {
    const card = $(`map-${key}`);
    const body = $(`map-body-${key}`);
    const src = state[key];

    if (!src) {
      card.hidden = true;
      return;
    }

    card.hidden = false;
    const { headers, map, parsed } = src;

    let amountFields = '';
    if (map.mode === 'two') {
      amountFields = `
        <div class="field">
          <label for="m-${key}-debit">გასავალი (დებეტი)</label>
          <select id="m-${key}-debit" data-src="${key}" data-field="debit">
            ${buildOptions(headers, map.debit, false)}
          </select>
        </div>
        <div class="field">
          <label for="m-${key}-credit">შემოსავალი (კრედიტი)</label>
          <select id="m-${key}-credit" data-src="${key}" data-field="credit">
            ${buildOptions(headers, map.credit, false)}
          </select>
        </div>
      `;
    } else if (map.mode === 'type') {
      amountFields = `
        <div class="field">
          <label for="m-${key}-amount">თანხის სვეტი</label>
          <select id="m-${key}-amount" data-src="${key}" data-field="amount">
            ${buildOptions(headers, map.amount, false)}
          </select>
        </div>
        <div class="field">
          <label for="m-${key}-type">ოპერაციის ტიპი</label>
          <select id="m-${key}-type" data-src="${key}" data-field="type">
            ${buildOptions(headers, map.type, false)}
          </select>
        </div>
      `;
    } else {
      amountFields = `
        <div class="field map-field-full">
          <label for="m-${key}-amount">თანხა (+ შემოსავალი, − გასავალი)</label>
          <select id="m-${key}-amount" data-src="${key}" data-field="amount">
            ${buildOptions(headers, map.amount, false)}
          </select>
        </div>
      `;
    }

    const previewItems = parsed.records
      .slice(0, 3)
      .map(
        (r) => `
          <div class="preview-item">
            <div class="preview-item-left">
              <span class="nowrap">${escapeHtml(r.dateStr)}</span>
              <span class="badge ${r.dir === 'in' ? 'badge-in' : 'badge-out'}">${r.dir === 'in' ? 'შემ.' : 'გას.'}</span>
              <span class="preview-desc">${escapeHtml(r.counterparty || r.description || '—')}</span>
            </div>
            <span class="preview-amt">${escapeHtml(formatMoney(r.amount))}</span>
          </div>
        `
      )
      .join('');

    const warnHtml =
      parsed.records.length === 0
        ? `<div class="map-warning">ამ სვეტებით ჩანაწერები ვერ ამოიცნო. შეამოწმეთ თარიღისა და თანხის სვეტები.</div>`
        : '';

    body.innerHTML = `
      <div class="map-meta">
        <span>ამოცნობილია: <strong>${parsed.records.length}</strong> ჩანაწერი</span>
        ${parsed.skipped > 0 ? `<span>გამოტოვებული სტრიქონი: ${parsed.skipped}</span>` : ''}
      </div>
      <div class="map-grid">
        <div class="field">
          <label for="m-${key}-date">თარიღი *</label>
          <select id="m-${key}-date" data-src="${key}" data-field="date">
            ${buildOptions(headers, map.date, false)}
          </select>
        </div>
        <div class="field">
          <label for="m-${key}-mode">თანხის ფორმატი</label>
          <select id="m-${key}-mode" data-src="${key}" data-field="mode">
            <option value="two"${map.mode === 'two' ? ' selected' : ''}>ორი სვეტი (გასავალი / შემოსავალი)</option>
            <option value="type"${map.mode === 'type' ? ' selected' : ''}>თანხა + ოპერაციის ტიპი</option>
            <option value="signed"${map.mode === 'signed' ? ' selected' : ''}>ერთი სვეტი (+ / −)</option>
          </select>
        </div>
        ${amountFields}
        <div class="field">
          <label for="m-${key}-counterparty">კონტრაგენტი</label>
          <select id="m-${key}-counterparty" data-src="${key}" data-field="counterparty">
            ${buildOptions(headers, map.counterparty, true)}
          </select>
        </div>
        <div class="field">
          <label for="m-${key}-description">დანიშნულება / შინაარსი</label>
          <select id="m-${key}-description" data-src="${key}" data-field="description">
            ${buildOptions(headers, map.description, true)}
          </select>
        </div>
        <div class="field map-field-full">
          <label for="m-${key}-doc">დოკუმენტის № (არასავალდებულო)</label>
          <select id="m-${key}-doc" data-src="${key}" data-field="doc">
            ${buildOptions(headers, map.doc, true)}
          </select>
        </div>
      </div>
      ${warnHtml}
      ${
        previewItems
          ? `<div class="map-preview">
               <p class="map-preview-title">პირველი ჩანაწერების გადახედვა</p>
               <div class="preview-list">${previewItems}</div>
             </div>`
          : ''
      }
    `;
  }

  function renderMappingSection() {
    const hasAny = Boolean(state.bank || state.book);
    $('step-map').hidden = !hasAny;
    $('step-settings').hidden = !(state.bank && state.book);
    renderMappingCard('bank');
    renderMappingCard('book');
  }

  function updateCompareButton() {
    const btn = $('btn-compare');
    const ready =
      state.bank &&
      state.book &&
      isMappingValid(state.bank) &&
      isMappingValid(state.book) &&
      state.bank.parsed.records.length > 0 &&
      state.book.parsed.records.length > 0;
    btn.disabled = !ready;
  }

  // ---------- Results Rendering ----------

  function hideResults() {
    state.results = null;
    $('step-results').hidden = true;
  }

  function renderResults() {
    const res = state.results;
    if (!res) return;

    $('step-results').hidden = false;

    // Check banner
    const banner = $('check-banner');
    if (res.discrepancies.length === 0 && Math.abs(res.netDiff) < 0.01) {
      banner.innerHTML = `
        <div class="banner banner-ok" role="status">
          <div>
            <strong>სრული თანხვედრა</strong>
            ყველა ჩანაწერი დაწყვილდა და საბანკო და საბუღალტრო ბრუნვები ზუსტად ემთხვევა.
          </div>
        </div>
      `;
    } else if (res.balanced) {
      banner.innerHTML = `
        <div class="banner banner-ok" role="status">
          <div>
            <strong>მათემატიკური შემოწმება გავლილია</strong>
            ბანკისა და ბუღალტერიის წმინდა ბრუნვის სხვაობა (${escapeHtml(formatSignedMoney(res.netDiff))}) სრულად აიხსნება ქვემოთ მოყვანილი ${res.discrepancies.length} სხვაობით.
          </div>
        </div>
      `;
    } else {
      banner.innerHTML = `
        <div class="banner banner-warn" role="status">
          <div>
            <strong>ყურადღება: სხვაობა ბოლომდე არ დაბალანსდა</strong>
            წმინდა ბრუნვის სხვაობა: ${escapeHtml(formatSignedMoney(res.netDiff))}, ახსნილი სხვაობა: ${escapeHtml(formatSignedMoney(res.explainedDiff))}.
          </div>
        </div>
      `;
    }

    // Summary cards
    $('summary').innerHTML = `
      <div class="stat-card">
        <div class="stat-label">სულ ჩანაწერები</div>
        <div class="stat-value">${res.bankCount} / ${res.bookCount}</div>
        <div class="stat-sub">ბანკი / ბუღალტერია</div>
      </div>
      <div class="stat-card stat-ok">
        <div class="stat-label">დაწყვილებული</div>
        <div class="stat-value">${res.pairs.length}</div>
        <div class="stat-sub">${res.dateDiffPairs > 0 ? `მათ შორის ${res.dateDiffPairs} თარიღის სხვაობით` : 'ყველა ზუსტი თარიღით'}</div>
      </div>
      <div class="stat-card ${res.discrepancies.length > 0 ? 'stat-danger' : 'stat-ok'}">
        <div class="stat-label">ნაპოვნი სხვაობები</div>
        <div class="stat-value">${res.discrepancies.length}</div>
        <div class="stat-sub">შესამოწმებელი ჩანაწერი</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">წმინდა ბრუნვის სხვაობა</div>
        <div class="stat-value">${escapeHtml(formatSignedMoney(res.netDiff))}</div>
        <div class="stat-sub">ბანკი: ${escapeHtml(formatSignedMoney(res.bankNet))} · ბუღ.: ${escapeHtml(formatSignedMoney(res.bookNet))}</div>
      </div>
    `;

    $('count-disc').textContent = String(res.discrepancies.length);
    $('count-pairs').textContent = String(res.pairs.length);

    state.activeFilter = 'all';
    renderFilters();
    renderDiscrepanciesTable();
    renderPairsTable();

    selectTab(res.discrepancies.length > 0 ? 'tab-disc' : 'tab-pairs', false);
    $('step-results').scrollIntoView({ behavior: 'smooth', block: 'start' });
    announce(`შედარება დასრულდა: ${res.pairs.length} დაწყვილებული, ${res.discrepancies.length} სხვაობა.`);
  }

  function renderFilters() {
    const res = state.results;
    const counts = {};
    for (const d of res.discrepancies) {
      counts[d.category] = (counts[d.category] || 0) + 1;
    }

    const pills = [
      { id: 'all', label: 'ყველა', count: res.discrepancies.length },
    ];
    for (const [cat, meta] of Object.entries(CATEGORY_META)) {
      if (counts[cat]) {
        pills.push({ id: cat, label: meta.label, count: counts[cat] });
      }
    }

    $('filters').innerHTML = pills
      .map(
        (p) => `
          <button type="button" class="filter-pill" data-filter="${p.id}" aria-pressed="${state.activeFilter === p.id}">
            ${escapeHtml(p.label)} <span class="pill-n">${p.count}</span>
          </button>
        `
      )
      .join('');
  }

  function renderDiscrepanciesTable() {
    const wrap = $('disc-table-wrap');
    const items =
      state.activeFilter === 'all'
        ? state.results.discrepancies
        : state.results.discrepancies.filter((d) => d.category === state.activeFilter);

    if (items.length === 0) {
      wrap.innerHTML = `<div class="empty-state">სხვაობები არ მოიძებნა 🎉</div>`;
      return;
    }

    const rowsHtml = items
      .map((d) => {
        const meta = CATEGORY_META[d.category] || { label: d.category, badge: '' };
        const primary = d.bank || d.book;
        const cp = primary.counterparty || '—';
        const desc = primary.description || '—';
        const docParts = [];
        if (d.bank && d.bank.doc) docParts.push(`ბანკი: ${d.bank.doc}`);
        if (d.book && d.book.doc) docParts.push(`ბუღ.: ${d.book.doc}`);

        const bankAmt = d.bank
          ? `${formatSignedMoney(d.bank.signed)}`
          : '—';
        const bookAmt = d.book
          ? `${formatSignedMoney(d.book.signed)}`
          : '—';

        return `
          <tr>
            <td><span class="badge ${meta.badge}">${escapeHtml(meta.label)}</span></td>
            <td class="nowrap">${escapeHtml(primary.dateStr)}</td>
            <td>
              <div>${escapeHtml(cp)}</div>
              <div class="muted">${escapeHtml(desc)}</div>
              ${docParts.length ? `<div class="muted">${escapeHtml(docParts.join(' · '))}</div>` : ''}
            </td>
            <td class="num">${escapeHtml(bankAmt)}</td>
            <td class="num">${escapeHtml(bookAmt)}</td>
            <td class="num"><strong>${escapeHtml(formatSignedMoney(d.impact))}</strong></td>
            <td class="muted">${escapeHtml(d.note)}</td>
          </tr>
        `;
      })
      .join('');

    wrap.innerHTML = `
      <div class="table-wrapper" tabindex="0" role="region" aria-label="სხვაობების ცხრილი">
        <table class="data-table">
          <thead>
            <tr>
              <th>კატეგორია</th>
              <th>თარიღი</th>
              <th>კონტრაგენტი და დანიშნულება</th>
              <th class="num">ბანკი</th>
              <th class="num">ბუღალტერია</th>
              <th class="num">გავლენა</th>
              <th>შენიშვნა</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
    `;
  }

  function renderPairsTable() {
    const wrap = $('pairs-table-wrap');
    const pairs = state.results.pairs;

    if (pairs.length === 0) {
      wrap.innerHTML = `<div class="empty-state">დაწყვილებული ჩანაწერები არ არის.</div>`;
      return;
    }

    const rowsHtml = pairs
      .map((p) => {
        const diffClass = p.dayDiff !== 0 ? ' class="row-date-diff"' : '';
        const dateNote =
          p.dayDiff === 0
            ? 'ზუსტი'
            : `${p.dayDiff > 0 ? '+' : ''}${p.dayDiff} დღე`;

        return `
          <tr${diffClass}>
            <td class="nowrap">${escapeHtml(p.bank.dateStr)}</td>
            <td class="nowrap">${escapeHtml(p.book.dateStr)}</td>
            <td class="nowrap muted">${escapeHtml(dateNote)}</td>
            <td>
              <div>${escapeHtml(p.bank.counterparty || p.book.counterparty || '—')}</div>
              <div class="muted">${escapeHtml(p.bank.description || p.book.description || '—')}</div>
            </td>
            <td>
              <span class="badge ${p.bank.dir === 'in' ? 'badge-in' : 'badge-out'}">
                ${p.bank.dir === 'in' ? 'შემოსავალი' : 'გასავალი'}
              </span>
            </td>
            <td class="num">${escapeHtml(formatMoney(p.bank.amount))}</td>
            <td class="muted nowrap">${escapeHtml([p.bank.doc, p.book.doc].filter(Boolean).join(' / ') || '—')}</td>
          </tr>
        `;
      })
      .join('');

    wrap.innerHTML = `
      <div class="table-wrapper" tabindex="0" role="region" aria-label="დაწყვილებული ჩანაწერების ცხრილი">
        <table class="data-table">
          <thead>
            <tr>
              <th>ბანკის თარიღი</th>
              <th>ბუღ. თარიღი</th>
              <th>სხვაობა</th>
              <th>კონტრაგენტი და დანიშნულება</th>
              <th>ტიპი</th>
              <th class="num">თანხა</th>
              <th>დოკუმენტი</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
    `;
  }

  // ---------- Tabs ----------

  function selectTab(tabId, focusTab) {
    const tabs = [$('tab-disc'), $('tab-pairs')];
    const panels = {
      'tab-disc': $('panel-disc'),
      'tab-pairs': $('panel-pairs'),
    };

    for (const tab of tabs) {
      const selected = tab.id === tabId;
      tab.setAttribute('aria-selected', String(selected));
      tab.tabIndex = selected ? 0 : -1;
      panels[tab.id].hidden = !selected;
      if (selected && focusTab) tab.focus();
    }
  }

  // ---------- Excel Export ----------

  function exportToExcel() {
    if (!state.results || !window.XLSX) return;
    const res = state.results;
    const wb = XLSX.utils.book_new();

    const summaryRows = [
      ['მაჩვენებელი', 'მნიშვნელობა'],
      ['საბანკო ფაილი', state.bank.fileName],
      ['საბუღალტრო ფაილი', state.book.fileName],
      ['ბანკის ჩანაწერები', res.bankCount],
      ['ბუღალტერიის ჩანაწერები', res.bookCount],
      ['დაწყვილებული წყვილები', res.pairs.length],
      ['სხვაობების რაოდენობა', res.discrepancies.length],
      ['ბანკის წმინდა ბრუნვა, ₾', res.bankNet],
      ['ბუღალტერიის წმინდა ბრუნვა, ₾', res.bookNet],
      ['წმინდა ბრუნვის სხვაობა, ₾', res.netDiff],
      ['ახსნილი სხვაობა, ₾', res.explainedDiff],
    ];
    const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
    wsSummary['!cols'] = [{ wch: 30 }, { wch: 36 }];
    XLSX.utils.book_append_sheet(wb, wsSummary, 'შეჯამება');

    const discRows = [
      ['კატეგორია', 'თარიღი', 'კონტრაგენტი', 'დანიშნულება', 'ბანკის დოკ.', 'ბუღ. დოკ.', 'ბანკი, ₾', 'ბუღალტერია, ₾', 'გავლენა, ₾', 'შენიშვნა'],
      ...res.discrepancies.map((d) => {
        const primary = d.bank || d.book;
        return [
          (CATEGORY_META[d.category] || {}).label || d.category,
          primary.dateStr,
          primary.counterparty,
          primary.description,
          d.bank ? d.bank.doc : '',
          d.book ? d.book.doc : '',
          d.bank ? d.bank.signed : '',
          d.book ? d.book.signed : '',
          d.impact,
          d.note,
        ];
      }),
    ];
    const wsDisc = XLSX.utils.aoa_to_sheet(discRows);
    wsDisc['!cols'] = [
      { wch: 24 }, { wch: 12 }, { wch: 26 }, { wch: 34 },
      { wch: 12 }, { wch: 12 }, { wch: 13 }, { wch: 14 }, { wch: 13 }, { wch: 40 },
    ];
    XLSX.utils.book_append_sheet(wb, wsDisc, 'სხვაობები');

    const pairRows = [
      ['ბანკის თარიღი', 'ბუღ. თარიღი', 'დღეების სხვაობა', 'ტიპი', 'თანხა, ₾', 'კონტრაგენტი', 'დანიშნულება', 'ბანკის დოკ.', 'ბუღ. დოკ.'],
      ...res.pairs.map((p) => [
        p.bank.dateStr,
        p.book.dateStr,
        p.dayDiff,
        p.bank.dir === 'in' ? 'შემოსავალი' : 'გასავალი',
        p.bank.amount,
        p.bank.counterparty || p.book.counterparty,
        p.bank.description || p.book.description,
        p.bank.doc,
        p.book.doc,
      ]),
    ];
    const wsPairs = XLSX.utils.aoa_to_sheet(pairRows);
    wsPairs['!cols'] = [
      { wch: 14 }, { wch: 14 }, { wch: 16 }, { wch: 13 },
      { wch: 13 }, { wch: 26 }, { wch: 36 }, { wch: 12 }, { wch: 12 },
    ];
    XLSX.utils.book_append_sheet(wb, wsPairs, 'დაწყვილებული');

    const today = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `shedareba_${today}.xlsx`);
  }

  // ---------- Reset ----------

  function resetAll() {
    state.bank = null;
    state.book = null;
    state.results = null;
    state.activeFilter = 'all';

    for (const key of SOURCES) {
      $(`input-${key}`).value = '';
      showFileError(key, '');
      renderLoadedFile(key);
    }

    $('step-map').hidden = true;
    $('step-settings').hidden = true;
    $('step-results').hidden = true;
    $('tol-days').value = '3';
    $('tol-amount').value = '0.00';
    updateCompareButton();
    window.scrollTo({ top: 0, behavior: 'smooth' });
    announce('ფორმა გასუფთავდა.');
  }

  // ---------- Event Wiring ----------

  function init() {
    for (const key of SOURCES) {
      const input = $(`input-${key}`);
      const drop = $(`drop-${key}`);
      const changeBtn = $(`change-${key}`);
      const sheetSelect = $(`sheet-${key}`);

      input.addEventListener('change', (e) => {
        const file = e.target.files && e.target.files[0];
        if (file) handleFile(key, file);
      });

      changeBtn.addEventListener('click', () => {
        input.value = '';
        input.click();
      });

      ['dragenter', 'dragover'].forEach((evt) => {
        drop.addEventListener(evt, (e) => {
          e.preventDefault();
          e.stopPropagation();
          drop.classList.add('is-dragover');
        });
      });

      ['dragleave', 'dragend'].forEach((evt) => {
        drop.addEventListener(evt, (e) => {
          e.preventDefault();
          e.stopPropagation();
          drop.classList.remove('is-dragover');
        });
      });

      drop.addEventListener('drop', (e) => {
        e.preventDefault();
        e.stopPropagation();
        drop.classList.remove('is-dragover');
        const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
        if (file) handleFile(key, file);
      });

      sheetSelect.addEventListener('change', (e) => {
        if (!state[key]) return;
        loadSheet(key, e.target.value);
        renderMappingCard(key);
        updateCompareButton();
        hideResults();
      });
    }

    // Delegated mapping select changes
    $('step-map').addEventListener('change', (e) => {
      const sel = e.target.closest('select[data-src]');
      if (!sel) return;
      const key = sel.dataset.src;
      const field = sel.dataset.field;
      const src = state[key];
      if (!src) return;

      if (field === 'mode') {
        src.map.mode = sel.value;
      } else {
        src.map[field] = Number(sel.value);
      }

      src.parsed = parseRecordsFromSource(src);
      renderMappingCard(key);
      updateCompareButton();
      hideResults();
    });

    // Compare button
    $('btn-compare').addEventListener('click', () => {
      if (!state.bank || !state.book) return;
      const tolDays = Math.max(0, Math.min(60, parseInt($('tol-days').value, 10) || 0));
      const tolAmount = Math.max(0, parseFloat($('tol-amount').value) || 0);
      state.results = reconcile(
        state.bank.parsed.records,
        state.book.parsed.records,
        tolDays,
        tolAmount
      );
      renderResults();
    });

    // Filter pills
    $('filters').addEventListener('click', (e) => {
      const btn = e.target.closest('button[data-filter]');
      if (!btn || !state.results) return;
      state.activeFilter = btn.dataset.filter;
      renderFilters();
      renderDiscrepanciesTable();
    });

    // Tabs click + keyboard navigation
    const tablist = $('tablist');
    tablist.addEventListener('click', (e) => {
      const tab = e.target.closest('[role="tab"]');
      if (tab) selectTab(tab.id, false);
    });

    tablist.addEventListener('keydown', (e) => {
      const tabs = Array.from(tablist.querySelectorAll('[role="tab"]'));
      const idx = tabs.indexOf(document.activeElement);
      if (idx === -1) return;

      let nextIdx = idx;
      if (e.key === 'ArrowRight') nextIdx = (idx + 1) % tabs.length;
      else if (e.key === 'ArrowLeft') nextIdx = (idx - 1 + tabs.length) % tabs.length;
      else if (e.key === 'Home') nextIdx = 0;
      else if (e.key === 'End') nextIdx = tabs.length - 1;
      else return;

      e.preventDefault();
      selectTab(tabs[nextIdx].id, true);
    });

    // Export & Reset
    $('btn-export').addEventListener('click', exportToExcel);
    $('btn-reset').addEventListener('click', resetAll);
  }

  document.addEventListener('DOMContentLoaded', init);
})();
