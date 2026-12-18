'use strict';

/* ═══════════════════════════════════════════════════════════════
   pitownik — app.js
   Kalkulator PIT-38 na podstawie raportów brokerskich (E*TRADE,
   XTB, IBKR, Trading 212, Revolut, eToro) — .xlsx/.xls/.xlsm/.csv
   ═══════════════════════════════════════════════════════════════ */

const WIRE_FEE_USD = 20.0; // $10 E*TRADE + $10 bank fee

// ─────────────────────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────────────────────

/** Escape HTML special characters to prevent XSS. */
function esc(val) {
  return String(val ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Format a number to fixed decimal places. */
function fmt(num, dec = 2) {
  return Number(num).toFixed(dec);
}

// ─────────────────────────────────────────────────────────────
// Date utilities
// ─────────────────────────────────────────────────────────────

/**
 * Convert a date value (JS Date object or "MM/DD/YYYY" string) to
 * an ISO "YYYY-MM-DD" string. Returns null for blank/dashes.
 */
function parseDateToIso(dateVal) {
  if (!dateVal || dateVal === '--') return null;

  if (dateVal instanceof Date) {
    // SheetJS returns local Date objects; read local components.
    const y = dateVal.getFullYear();
    const m = String(dateVal.getMonth() + 1).padStart(2, '0');
    const d = String(dateVal.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  const s = String(dateVal).trim();

  // MM/DD/YYYY  (E*TRADE export format when stored as text)
  const mmddyyyy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (mmddyyyy) {
    return `${mmddyyyy[3]}-${mmddyyyy[1].padStart(2, '0')}-${mmddyyyy[2].padStart(2, '0')}`;
  }

  // Already YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

  throw new Error(`Nieznany format daty: ${dateVal}`);
}

/** Format an ISO date string or date value as "DD.MM.YYYY". */
function formatDate(isoOrDateVal) {
  const iso = typeof isoOrDateVal === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(isoOrDateVal)
    ? isoOrDateVal
    : parseDateToIso(isoOrDateVal);
  if (!iso) return '—';
  const [y, m, d] = iso.split('-');
  return `${d}.${m}.${y}`;
}

/**
 * Trade date with its tax date (settlement) in brackets, e.g.
 * "05.01.2026 (rozl. 07.01.2026)". Bare date when both are the same.
 */
function fmtWithSettle(iso, settleIso) {
  if (!iso) return '—';
  const tax = settlementDate(iso, settleIso);
  return tax === iso
    ? esc(formatDate(iso))
    : `${esc(formatDate(iso))} <span class="muted-text">(rozl. ${esc(formatDate(tax))})</span>`;
}

/** Subtract n calendar days from an ISO date string; return new ISO string. */
function subtractDays(isoDate, n) {
  const [y, m, d] = isoDate.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() - n);
  return isoDateOf(dt);
}

/** ISO "YYYY-MM-DD" string for a Date object (UTC components). */
function isoDateOf(dt) {
  return [
    String(dt.getUTCFullYear()),
    String(dt.getUTCMonth() + 1).padStart(2, '0'),
    String(dt.getUTCDate()).padStart(2, '0'),
  ].join('-');
}

// ─────────────────────────────────────────────────────────────
// Settlement dates (dzień rozliczenia = przeniesienie własności)
// ─────────────────────────────────────────────────────────────

/**
 * Day the tax event happens. Przychód z odpłatnego zbycia papierów
 * wartościowych powstaje w momencie przeniesienia na nabywcę własności
 * (art. 17 ust. 1ab pkt 1 ustawy o PIT), a to przy transakcjach
 * giełdowych następuje przy rozliczeniu (art. 7 ust. 2 ustawy o obrocie
 * instrumentami finansowymi). Rozliczenie: T+2 (rynek UE) albo T+1
 * (rynek USA od 28.05.2024). Raporty, które podają własną datę
 * rozliczenia (IBKR — kolumna "Settle Date"), przekazują ją wprost
 * i wtedy wygrywa ona z ustawieniem.
 */
let settlementMode = 'T2'; // 'T2' | 'T1' | 'trade'

function setSettlementMode(mode) {
  if (!['T2', 'T1', 'trade'].includes(mode)) {
    throw new Error(`Nieznany tryb rozliczenia: ${mode}`);
  }
  settlementMode = mode;
}

function getSettlementMode() {
  return settlementMode;
}

/**
 * Add n settlement (business) days to an ISO date string. Weekends and
 * Polish public holidays are skipped — no settlement happens then.
 * Foreign holidays (US market under T+1) are not modelled.
 */
function addBusinessDays(isoDate, n) {
  const [y, m, d] = isoDate.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  let left = n;
  while (left > 0) {
    dt.setUTCDate(dt.getUTCDate() + 1);
    const dow = dt.getUTCDay();
    const iso = isoDateOf(dt);
    if (dow !== 0 && dow !== 6 && !isPolishHoliday(iso)) left--;
  }
  return isoDateOf(dt);
}

/** Easter Sunday (Gregorian) via the Meeus/Jones/Butcher algorithm. */
function easterSunday(year) {
  const a = year % 19, b = Math.floor(year / 100), c = year % 100;
  const d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4), k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31);
  const day = ((h + l - 7 * m + 114) % 31) + 1;
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

/**
 * Polish public holidays (dni ustawowo wolne od pracy): fixed dates plus
 * Easter Sunday, Easter Monday (Wielkanoc / Poniedziałek Wielkanocny)
 * and Corpus Christi (Boże Ciało — 60 days after Easter).
 */
function isPolishHoliday(isoDate) {
  const md = isoDate.slice(5);
  const fixed = new Set([
    '01-01', // Nowy Rok
    '01-06', // Trzech Króli
    '05-01', // Święto Pracy
    '05-03', // Święto Konstytucji 3 Maja
    '08-15', // Wniebowzięcie NMP
    '11-01', // Wszystkich Świętych
    '11-11', // Święto Niepodległości
    '12-25', // Boże Narodzenie
    '12-26', // Drugi dzień Świąt Bożego Narodzenia
  ]);
  if (fixed.has(md)) return true;

  const easter = easterSunday(Number(isoDate.slice(0, 4)));
  return isoDate === easter ||
    isoDate === subtractDays(easter, -1) ||   // Poniedziałek Wielkanocny
    isoDate === subtractDays(easter, -60);    // Boże Ciało
}

/** Tax date for a transaction date; an explicit settle date always wins. */
function settlementDate(iso, explicitSettleIso = null) {
  if (!iso) return iso;
  if (explicitSettleIso) return explicitSettleIso;
  if (settlementMode === 'trade') return iso;
  return addBusinessDays(iso, settlementMode === 'T1' ? 1 : 2);
}

/** Tax date of the revenue leg / cost leg of a closed position. */
function saleTaxIso(p) {
  return settlementDate(p.saleIso, p.saleSettleIso);
}

function costTaxIso(p) {
  return settlementDate(p.costIso, p.costSettleIso);
}

// ─────────────────────────────────────────────────────────────
// Rounding & tax (art. 63 Ordynacji podatkowej, stawka 19%)
// ─────────────────────────────────────────────────────────────

const TAX_RATE = 0.19;

/**
 * art. 63 § 1 Ordynacji podatkowej: podstawę obliczenia podatku i sam
 * podatek zaokrągla się do pełnych złotych (końcówki od 50 gr w górę).
 */
function roundPln(x) {
  return x < 0 ? -Math.round(-x) : Math.round(x);
}

/**
 * art. 63 § 1a Ordynacji podatkowej: podstawy opodatkowania i kwoty
 * podatków od art. 30a ust. 1 pkt 1-3 ustawy o PIT (m.in. dywidendy
 * i odsetki) zaokrągla się do pełnych groszy w górę.
 */
function roundUpGrosze(x) {
  const v = Math.ceil(x * 100 - 1e-6) / 100;
  return v === 0 ? 0 : v; // bez -0
}

/**
 * Podstawa i podatek dla kapitałów pieniężnych (PIT-38).
 * Strata w danym roku nie daje podatku ujemnego — można ją odnieść
 * na lata kolejne (art. 9 ust. 2 ustawy o PIT: max 50% kwoty straty
 * rocznie, nie więcej niż dochód roku, przez 5 lat).
 */
function taxFromBase(taxablePln, lossDeductionPln = 0) {
  const deduction = Math.max(0, Math.min(lossDeductionPln || 0, Math.max(0, taxablePln)));
  const base = roundPln(taxablePln - deduction);
  const tax = base > 0 ? roundPln(base * TAX_RATE) : 0;
  return { deduction, base, tax };
}

// ─────────────────────────────────────────────────────────────
// Position → PLN (art. 11a ust. 1 i 2 ustawy o PIT: kurs NBP
// z ostatniego dnia roboczego poprzedzającego dzień uzyskania
// przychodu / poniesienia kosztu)
// ─────────────────────────────────────────────────────────────

/** Fees of a closed position: acquisition leg + sale leg. */
function posFees(p) {
  return (p.buyFeeValue || 0) + (p.saleFeeValue || 0);
}

/** Cost of a position in its own currency (fees optional). */
function posCostValue(p, includeFees = true) {
  return p.costValue + (includeFees ? posFees(p) : 0);
}

/** Przychód w PLN — kursem z dnia rozliczenia sprzedaży. */
function posRevenuePln(p, rates, currency = p.currency) {
  return p.revenueValue * rateFor(rates, currency, saleTaxIso(p)).rate;
}

/**
 * Koszty w PLN. Nabycie (i prowizja zakupu) — kursem z dnia rozliczenia
 * zakupu; prowizja sprzedaży jest ponoszona przy zbyciu, więc idzie
 * kursem z dnia rozliczenia sprzedaży (art. 11a ust. 2).
 */
function posCostPln(p, rates, currency = p.currency, includeFees = true) {
  const costRate = rateFor(rates, currency, costTaxIso(p)).rate;
  let cost = (p.costValue + (includeFees ? (p.buyFeeValue || 0) : 0)) * costRate;
  if (includeFees && p.saleFeeValue) {
    cost += p.saleFeeValue * rateFor(rates, currency, saleTaxIso(p)).rate;
  }
  return cost;
}

// ─────────────────────────────────────────────────────────────
// XLSX parsing
// ─────────────────────────────────────────────────────────────

/**
 * Parse an ArrayBuffer containing a .xlsx file and return only
 * the "Sell" transaction rows as an array of plain objects.
 */
function readTransactions(arrayBuffer) {
  const workbook = XLSX.read(new Uint8Array(arrayBuffer), {
    type: 'array',
    cellDates: true,  // parse date cells as JS Date objects
  });
  const worksheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    raw: true,        // keep numbers as numbers
    cellDates: true,
    defval: null,     // use null for empty cells
  });
  return rows.filter(row => row['Record Type'] === 'Sell');
}

// ─────────────────────────────────────────────────────────────
// XTB report parsing
// ─────────────────────────────────────────────────────────────

/**
 * Convert an Excel serial date number (1900 date system) to an ISO
 * "YYYY-MM-DD" string. XTB report times are UTC, so the date part is
 * taken in UTC as well.
 */
function excelSerialToIso(serial) {
  const n = Number(serial);
  if (!Number.isFinite(n)) {
    throw new Error(`Nieprawidłowa data (Excel serial): ${serial}`);
  }
  const days = Math.floor(n);
  return new Date((days - 25569) * 86400000).toISOString().slice(0, 10);
}

/**
 * Convert a date cell value from an XTB report to an ISO "YYYY-MM-DD"
 * string. XTB stores dates as Excel serial numbers with a UTC time
 * fraction; text values fall back to parseDateToIso().
 */
function xtbDateToIso(val) {
  if (val === null || val === undefined || val === '' || val === '--') return null;
  if (typeof val === 'number') return excelSerialToIso(val);

  const s = String(val).trim();

  // "YYYY-MM-DD HH:MM[:SS]" — drop the time part
  const isoWithTime = s.match(/^(\d{4}-\d{2}-\d{2})[ T]\d{1,2}:\d{2}/);
  if (isoWithTime) return isoWithTime[1];

  return parseDateToIso(val);
}

/** Find an XTB worksheet by case-insensitive name; null if absent. */
function xtbSheet(workbook, name) {
  const wanted = name.trim().toLowerCase();
  const sheetName = workbook.SheetNames.find(n => n.trim().toLowerCase() === wanted);
  return sheetName ? workbook.Sheets[sheetName] : null;
}

/** True if the workbook looks like an XTB account statement. */
function isXtbWorkbook(workbook) {
  const names = workbook.SheetNames.map(n => n.trim().toLowerCase());
  if (names.includes('closed positions') || names.includes('cash operations')) return true;

  // Fallback: look for XTB column headers in the first rows of sheet 1.
  const ws = workbook.Sheets[workbook.SheetNames[0]];
  if (!ws) return false;
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const flat = rows.slice(0, 10).flat().map(v => String(v ?? '').trim());
  return flat.includes('Close Time (UTC)') && flat.includes('Position ID');
}

/**
 * Parse one XTB worksheet into an array of objects keyed by its header
 * row. XTB sheets start with a few rows of report metadata, so the header
 * row is located by an exact marker cell value.
 */
function xtbSheetRecords(worksheet, headerMarker) {
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1, raw: true, defval: null, blankrows: true,
  });
  const headerIdx = rows.findIndex(
    r => r.some(c => String(c ?? '').trim() === headerMarker),
  );
  if (headerIdx === -1) {
    throw new Error(`Nie znaleziono wiersza nagłówka "${headerMarker}"`);
  }

  const headers = rows[headerIdx].map(h => String(h ?? '').trim());
  const records = [];
  for (const row of rows.slice(headerIdx + 1)) {
    const rec = {};
    let hasValue = false;
    headers.forEach((h, i) => {
      const v = row[i] ?? null;
      rec[h] = v;
      if (v !== null && v !== '') hasValue = true;
    });
    if (hasValue) records.push(rec);
  }
  return records;
}

/** Detect the account currency of an XTB report ("USD", "PLN", ...). */
function xtbCurrency(workbook, fileName) {
  const ws = xtbSheet(workbook, 'Open Positions');
  if (ws) {
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
    const headerIdx = rows.findIndex(
      r => r.some(c => String(c ?? '').trim() === 'Currency'),
    );
    if (headerIdx !== -1) {
      const col = rows[headerIdx]
        .findIndex(c => String(c ?? '').trim() === 'Currency');
      for (const row of rows.slice(headerIdx + 1)) {
        const m = String(row[col] ?? '').trim().match(/^[A-Za-z]{3}$/);
        if (m) return m[0].toUpperCase();
      }
    }
  }

  // Report file names look like "USD_51672638_2025-12-31_2026-11-20.xlsx"
  const m = String(fileName ?? '').match(/^([A-Za-z]{3})_/);
  return m ? m[1].toUpperCase() : 'USD';
}

/**
 * Parse an ArrayBuffer containing an XTB account statement (.xlsx).
 * Returns { currency, positions, interestOps, interestTaxOps } where each
 * position carries both legs of the closed trade:
 *   revenueValue / saleIso  — the sale leg (przychód),
 *   costValue   / costIso   — the purchase leg (koszt uzyskania).
 */
function readXtbReport(arrayBuffer, fileName) {
  const workbook = XLSX.read(new Uint8Array(arrayBuffer), {
    type: 'array',
    cellDates: false, // keep dates as raw Excel serial numbers
  });

  const currency = xtbCurrency(workbook, fileName);

  const closedWs = xtbSheet(workbook, 'Closed Positions');
  if (!closedWs) throw new Error('Nie znaleziono arkusza "Closed Positions"');

  const positions = xtbSheetRecords(closedWs, 'Close Time (UTC)')
    .filter(r => {
      const name = String(r['Instrument'] ?? '').trim();
      return name !== '' && !/^(profit\/loss|total)$/i.test(name);
    })
    .map(r => {
      const type = String(r['Type'] ?? 'BUY').trim().toUpperCase();
      const isShort = type === 'SELL';
      // "Sale Value" / "Purchase Value" are named after the transaction
      // leg. For a long (BUY) position the sale is the closing trade and
      // the purchase is the opening trade; for a short (SELL) position the
      // sale is the opening trade and the purchase closes the position.
      const saleIso = xtbDateToIso(
        r[isShort ? 'Open Time (UTC)' : 'Close Time (UTC)']);
      const costIso = xtbDateToIso(
        r[isShort ? 'Close Time (UTC)' : 'Open Time (UTC)']);
      if (!saleIso || !costIso) {
        throw new Error(
          `Pozycja ${String(r['Ticker'] ?? '?').trim()} bez daty otwarcia/zamknięcia`);
      }

      // Commission / Swap / Taxes are separate columns in the statement.
      // The file does not split them between the opening and the closing
      // trade, so they are split evenly: the acquisition part is converted
      // at the purchase rate, the sale part at the sale rate (art. 11a
      // ust. 2 ustawy o PIT). Whether Purchase/Sale Value already include
      // them is report-dependent — hence the UI toggle in the results.
      const fees = ['Commission', 'Swap', 'Taxes']
        .reduce((s, col) => s + Math.abs(Number(r[col] ?? 0) || 0), 0);

      return {
        instrument: String(r['Instrument'] ?? '').trim(),
        ticker: String(r['Ticker'] ?? '').trim(),
        category: String(r['Category'] ?? '').trim(),
        type,
        currency,
        volume: Number(r['Volume'] ?? 0) || 0,
        openPrice: Number(r['Open Price'] ?? 0) || 0,
        closePrice: Number(r['Close Price'] ?? 0) || 0,
        costValue: Number(r['Purchase Value'] ?? 0) || 0,
        revenueValue: Number(r['Sale Value'] ?? 0) || 0,
        buyFeeValue: fees / 2,
        saleFeeValue: fees / 2,
        profit: Number(r['Profit/Loss'] ?? 0) || 0,
        saleIso,
        costIso,
      };
    });

  const interestOps = [];
  const interestTaxOps = [];
  const cashWs = xtbSheet(workbook, 'Cash Operations');
  if (cashWs) {
    for (const r of xtbSheetRecords(cashWs, 'Amount')) {
      const type = String(r['Type'] ?? '').trim().toLowerCase();
      if (type !== 'free funds interest' && type !== 'free funds interest tax') continue;
      const op = {
        iso: xtbDateToIso(r['Time']),
        amount: Number(r['Amount'] ?? 0) || 0,
      };
      if (type === 'free funds interest') interestOps.push(op);
      else interestTaxOps.push(op);
    }
  }

  return {
    currency,
    positions,
    interestOps,
    interestTaxOps,
  };
}

/**
 * Group XTB positions by the tax date of the sale (settlement date —
 * the day the revenue arises), sorted chronologically.
 */
function xtbGroupBySaleDate(positions) {
  const groups = new Map();
  for (const p of positions) {
    const key = saleTaxIso(p);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(p);
  }
  return new Map([...groups.entries()].sort((a, b) => a[0].localeCompare(b[0])));
}

/**
 * NBP rate entry for one XTB row. Accounts held in PLN need no conversion
 * (rate 1). Otherwise the rates map holds the NBP rate from the last
 * business day before the tax date (day of settlement) — the same rule
 * as in the E*TRADE flow.
 */
function xtbRate(rates, currency, iso) {
  return rateFor(rates, currency, iso);
}

/**
 * Per-tax-year XTB summary: revenue, cost and taxable amount in the
 * account currency and PLN plus the 19% tax. Each side is converted at
 * the NBP rate of its own tax date (revenue — sale settlement date, cost —
 * purchase settlement date), with the sale-leg fee converted at the sale
 * rate. Podstawa i podatek są zaokrąglone do pełnych złotych
 * (art. 63 § 1 Ordynacji podatkowej).
 */
function xtbYearSummaries(positions, rates, currency, includeFees = true) {
  const byYear = new Map();
  for (const p of positions) {
    const year = saleTaxIso(p).slice(0, 4);
    if (!byYear.has(year)) {
      byYear.set(year, {
        year, revenue: 0, revenuePln: 0, cost: 0, costPln: 0, fees: 0, feesPln: 0,
      });
    }
    const y = byYear.get(year);
    y.revenue += p.revenueValue;
    y.revenuePln += posRevenuePln(p, rates, currency);
    y.cost += posCostValue(p, includeFees);
    y.costPln += posCostPln(p, rates, currency, includeFees);
    y.fees += posFees(p);
    y.feesPln += includeFees
      ? (p.buyFeeValue || 0) * rateFor(rates, currency, costTaxIso(p)).rate
        + (p.saleFeeValue || 0) * rateFor(rates, currency, saleTaxIso(p)).rate
      : 0;
  }

  return [...byYear.values()]
    .sort((a, b) => a.year.localeCompare(b.year))
    .map(y => {
      const taxablePln = y.revenuePln - y.costPln;
      const t = taxFromBase(taxablePln);
      return {
        ...y,
        taxable: y.revenue - y.cost,
        taxablePln,
        basePln: t.base,
        taxPln: t.tax,
      };
    });
}

// ─────────────────────────────────────────────────────────────
// NBP API
// ─────────────────────────────────────────────────────────────

/**
 * Fetch the average (table A) rate from NBP against PLN for the last
 * business day before the given ISO date. Currency defaults to USD
 * (E*TRADE flow); XTB reports pass the account currency.
 * Retries up to 7 days back on 404 (weekends / public holidays).
 * Returns { rate: number, effectiveDate: string }.
 */
async function getNbpRate(isoDate, currency = 'usd') {
  let day = subtractDays(isoDate, 1);
  const code = String(currency).toLowerCase();

  for (let attempt = 0; attempt < 7; attempt++) {
    const url =
      `https://api.nbp.pl/api/exchangerates/rates/a/${code}/${day}/?format=json`;
    let resp;
    try {
      resp = await fetch(url);
    } catch (err) {
      throw new Error(`Błąd połączenia z NBP API: ${err.message}`);
    }

    if (resp.ok) {
      const data = await resp.json();
      return {
        rate: data.rates[0].mid,
        effectiveDate: data.rates[0].effectiveDate,
      };
    }

    if (resp.status === 404) {
      day = subtractDays(day, 1); // try the previous day
    } else {
      throw new Error(`NBP API zwróciło błąd ${resp.status} dla daty ${day}`);
    }
  }

  throw new Error(
    `Nie udało się pobrać kursu NBP dla daty ${isoDate} (sprawdzono 7 dni wstecz)`,
  );
}

/**
 * Fetch NBP rates for an array of ISO date strings.
 * Deduplicates and sorts dates; calls onProgress(iso, {rate, effectiveDate})
 * after each successful lookup. Currency defaults to USD.
 *
 * Uses NBP *range* queries — one request per ~year of data instead of one
 * request per date. Rapid single-date requests are throttled by NBP and
 * fail with connection errors ("Load failed") on files with many dates.
 * Returns a Map of ISO date string → { rate, effectiveDate }.
 */
async function fetchNbpRates(isoDateArray, onProgress, currency = 'usd') {
  const unique = [...new Set(isoDateArray.filter(Boolean))].sort();
  const ratesMap = new Map();
  if (unique.length === 0) return ratesMap;

  const code = String(currency).toLowerCase();
  const available = await fetchNbpRateRange(
    code,
    subtractDays(unique[0], 7),
    unique[unique.length - 1],
  );

  for (const iso of unique) {
    const entry = findPrevBusinessRate(available, iso);
    if (!entry) {
      throw new Error(
        `Nie udało się pobrać kursu NBP dla daty ${iso} (sprawdzono 7 dni wstecz)`,
      );
    }
    const result = { rate: entry.mid, effectiveDate: entry.effectiveDate };
    ratesMap.set(iso, result);
    if (onProgress) onProgress(iso, result);
  }

  return ratesMap;
}

/**
 * Last NBP rate strictly before isoDate, looking back at most 7 days
 * (the same window as the single-date getNbpRate() fallback).
 * `ratesAsc` is an ascending array of { effectiveDate, mid }.
 */
function findPrevBusinessRate(ratesAsc, isoDate) {
  const limit = subtractDays(isoDate, 7);
  let found = null;
  for (const r of ratesAsc) {
    if (r.effectiveDate < isoDate && r.effectiveDate >= limit) found = r;
  }
  return found;
}

/**
 * Fetch NBP table A rates for [fromIso, toIso] using range queries
 * (max 367 days per request; consecutive chunks overlap so that the
 * 7-day "previous business day" window stays covered). The end date is
 * clamped to today — NBP rejects future ranges with an error.
 * Returns an ascending array of { effectiveDate, mid }.
 */
async function fetchNbpRateRange(currencyCode, fromIso, toIso) {
  const today = new Date().toISOString().slice(0, 10);
  const end = toIso > today ? today : toIso;

  const CHUNK = 365;  // NBP allows up to 367 days per range query
  const OVERLAP = 7;  // keeps the 7-day lookup window covered across chunks

  const out = [];
  let chunkStart = fromIso;
  while (chunkStart <= end) {
    let chunkEnd = subtractDays(chunkStart, -CHUNK);
    if (chunkEnd > end) chunkEnd = end;

    for (const r of await fetchNbpChunk(currencyCode, chunkStart, chunkEnd)) {
      if (!out.some(x => x.effectiveDate === r.effectiveDate)) out.push(r);
    }

    if (chunkEnd === end) break;
    chunkStart = subtractDays(chunkEnd, OVERLAP - 1);
  }

  out.sort((a, b) => a.effectiveDate.localeCompare(b.effectiveDate));
  return out;
}

/**
 * One NBP range request with retries on transient network errors and
 * rate limiting. A 404 means "no quotes in this range" (e.g. weekends
 * only) and yields an empty list.
 */
async function fetchNbpChunk(currencyCode, fromIso, toIso) {
  const url =
    `https://api.nbp.pl/api/exchangerates/rates/a/${currencyCode}` +
    `/${fromIso}/${toIso}/?format=json`;

  for (let attempt = 1; attempt <= 3; attempt++) {
    let resp;
    try {
      resp = await fetch(url);
    } catch (err) {
      if (attempt < 3) {
        await new Promise(r => setTimeout(r, 400 * attempt));
        continue;
      }
      throw new Error(`Błąd połączenia z NBP API: ${err.message}`);
    }

    if (resp.ok) {
      const data = await resp.json();
      return data.rates ?? [];
    }
    if (resp.status === 404) return [];
    if ((resp.status === 429 || resp.status >= 500) && attempt < 3) {
      await new Promise(r => setTimeout(r, 400 * attempt));
      continue;
    }
    throw new Error(
      `NBP API zwróciło błąd ${resp.status} dla zakresu ${fromIso}–${toIso}`);
  }
  return [];
}

// ─────────────────────────────────────────────────────────────
// Grouping
// ─────────────────────────────────────────────────────────────

/**
 * Group transactions by the tax date of the sale: the settlement date,
 * when the revenue arises (art. 17 ust. 1ab pkt 1 ustawy o PIT).
 * Preserves order.
 */
function groupBySaleDate(transactions) {
  const groups = new Map();
  for (const t of transactions) {
    const key = settlementDate(parseDateToIso(t['Date Sold']));
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(t);
  }
  return groups;
}

// ─────────────────────────────────────────────────────────────
// HTML rendering
// ─────────────────────────────────────────────────────────────

function renderTransactionsTable(txns, isRsu, saleRate) {
  if (isRsu) {
    const rows = txns.map((t, i) => {
      const proc = t['Total Proceeds'] ?? 0;
      return `<tr>
        <td class="num">${i + 1}</td>
        <td>${esc(t['Symbol'])}</td>
        <td class="num">${fmt(t['Quantity'] ?? 0, 3)}</td>
        <td class="num">${fmt(proc)}</td>
        <td class="num">${fmt(proc * saleRate)}</td>
      </tr>`;
    }).join('');

    const totQty  = txns.reduce((s, t) => s + (t['Quantity']      ?? 0), 0);
    const totProc = txns.reduce((s, t) => s + (t['Total Proceeds'] ?? 0), 0);

    return `<table class="transactions-table">
      <thead><tr>
        <th>Lp</th><th>Symbol</th><th>Ilość</th>
        <th>Przychód USD</th><th>Przychód PLN</th>
      </tr></thead>
      <tbody>${rows}</tbody>
      <tfoot><tr>
        <td></td><td></td>
        <td class="num">${fmt(totQty, 3)}</td>
        <td class="num">${fmt(totProc)}</td>
        <td class="num">${fmt(totProc * saleRate)}</td>
      </tr></tfoot>
    </table>`;
  }

  // ESPP table
  const rows = txns.map((t, i) => {
    const proc = t['Total Proceeds']  ?? 0;
    const acq  = t['Acquisition Cost'] ?? 0;
    return `<tr>
      <td class="num">${i + 1}</td>
      <td>${esc(t['Symbol'])}</td>
      <td class="num">${fmt(t['Quantity'] ?? 0, 3)}</td>
      <td class="num">${fmt(proc)}</td>
      <td class="num">${fmt(acq)}</td>
      <td class="num">${fmt(proc - acq)}</td>
    </tr>`;
  }).join('');

  const totQty  = txns.reduce((s, t) => s + (t['Quantity']        ?? 0), 0);
  const totProc = txns.reduce((s, t) => s + (t['Total Proceeds']  ?? 0), 0);
  const totCost = txns.reduce((s, t) => s + (t['Acquisition Cost'] ?? 0), 0);

  return `<table class="transactions-table">
    <thead><tr>
      <th>Lp</th><th>Symbol</th><th>Ilość</th>
      <th>Przychód USD</th><th>Koszt USD</th><th>Zysk USD</th>
    </tr></thead>
    <tbody>${rows}</tbody>
    <tfoot><tr>
      <td></td><td></td>
      <td class="num">${fmt(totQty, 3)}</td>
      <td class="num">${fmt(totProc)}</td>
      <td class="num">${fmt(totCost)}</td>
      <td class="num">${fmt(totProc - totCost)}</td>
    </tr></tfoot>
  </table>`;
}

function renderSaleGroup(taxIso, txns, nbpRates) {
  const { rate: saleRate, effectiveDate: saleRateDate } =
    nbpRates.get(taxIso);
  const saleTradeIso = parseDateToIso(txns[0]['Date Sold']);

  const isEspp  = txns.every(t => t['Plan Type'] === 'ESPP');
  const isRsu   = txns.every(t => t['Plan Type'] === 'RS');
  const planTypes = [
    ...new Set(
      txns.map(t => (t['Plan Type'] === 'RS' ? 'RSU' : (t['Plan Type'] ?? '?')))
    ),
  ].sort().join(', ');
  const typeClass = isRsu ? 'rsu' : isEspp ? 'espp' : 'mixed';

  const totalProceeds    = txns.reduce((s, t) => s + (t['Total Proceeds'] ?? 0), 0);
  const totalProceedsPln = totalProceeds * saleRate;
  const netTransfer      = totalProceeds - WIRE_FEE_USD;
  const netTransferPln   = netTransfer * saleRate;
  const pricePerShare    = txns[0]['Proceeds Per Share'] ?? 0;

  let packageCostUsd = 0;
  let packageCostPln = 0;
  let costRate       = null;
  let costRateDate   = null;

  if (isEspp) {
    packageCostUsd = txns.reduce((s, t) => s + (t['Acquisition Cost'] ?? 0), 0);
    // Koszt jest ponoszony przy nabyciu — kurs z dnia rozliczenia zakupu.
    const purchaseTaxIso = settlementDate(parseDateToIso(txns[0]['Purchase Date']));
    ({ rate: costRate, effectiveDate: costRateDate } = nbpRates.get(purchaseTaxIso));
    packageCostPln = packageCostUsd * costRate;
  }

  const taxableUsd = totalProceeds  - packageCostUsd;
  const taxablePln = totalProceedsPln - packageCostPln;

  const nbpCostRow = isEspp
    ? `<div class="meta-row">
        <span class="meta-label">Kurs NBP koszt (${esc(costRateDate)}):</span>
        <span class="meta-value">${fmt(costRate, 4)} PLN/USD</span>
       </div>`
    : '';

  const esppCostSummaryRow = isEspp
    ? `<tr>
        <td>Koszt ESPP</td>
        <td class="num">${fmt(packageCostUsd)}</td>
        <td class="num">${fmt(packageCostPln)}</td>
        <td class="note">(kurs z ${esc(costRateDate)})</td>
       </tr>`
    : '';

  return `
  <div class="sale-group ${typeClass}">
    <div class="sale-header">
      ${saleTradeIso && saleTradeIso !== taxIso ? `
      <div class="meta-row">
        <span class="meta-label">Data transakcji sprzedaży:</span>
        <span class="meta-value">${esc(formatDate(saleTradeIso))}</span>
      </div>` : ''}
      <div class="meta-row">
        <span class="meta-label">Data rozliczenia (przychód):</span>
        <span class="meta-value">${esc(formatDate(taxIso))}</span>
      </div>
      <div class="meta-row">
        <span class="meta-label">Typ:</span>
        <span class="meta-value">
          <span class="type-badge ${typeClass}">${esc(planTypes)}</span>
        </span>
      </div>
      <div class="meta-row">
        <span class="meta-label">Cena akcji:</span>
        <span class="meta-value">${fmt(pricePerShare)} USD</span>
      </div>
      <div class="meta-row">
        <span class="meta-label">Kurs NBP przychód (${esc(saleRateDate)}):</span>
        <span class="meta-value">${fmt(saleRate, 4)} PLN/USD</span>
      </div>
      ${nbpCostRow}
      <div class="meta-row">
        <span class="meta-label">Liczba transakcji:</span>
        <span class="meta-value">${txns.length}</span>
      </div>
    </div>

    <div class="table-wrap">
      ${renderTransactionsTable(txns, isRsu, saleRate)}
    </div>

    <div class="group-summary">
      <table class="summary-subtable">
        <thead>
          <tr><th></th><th>USD</th><th>PLN</th><th></th></tr>
        </thead>
        <tbody>
          <tr>
            <td>Przychód (podat.)</td>
            <td class="num">${fmt(totalProceeds)}</td>
            <td class="num">${fmt(totalProceedsPln)}</td>
            <td></td>
          </tr>
          <tr class="muted-row">
            <td>Opłata za przelew</td>
            <td class="num">${fmt(WIRE_FEE_USD)}</td>
            <td class="num">${fmt(WIRE_FEE_USD * saleRate)}</td>
            <td class="note">(informacyjnie)</td>
          </tr>
          <tr class="muted-row">
            <td>Przelew na konto</td>
            <td class="num">${fmt(netTransfer)}</td>
            <td class="num">${fmt(netTransferPln)}</td>
            <td class="note">(informacyjnie)</td>
          </tr>
          ${esppCostSummaryRow}
          <tr class="taxable-row">
            <td><strong>Do opodatkowania</strong></td>
            <td class="num"><strong>${fmt(taxableUsd)}</strong></td>
            <td class="num"><strong>${fmt(taxablePln)}</strong></td>
            <td></td>
          </tr>
        </tbody>
      </table>
    </div>
  </div>`;
}

/**
 * Podsumowanie roczne przepływu E*TRADE (RSU + ESPP) dla jednego roku
 * podatkowego. Rok wyznacza data rozliczenia sprzedaży — sprzedaż
 * z końcówki grudnia przechodzi na następny rok. Podstawa i podatek
 * zaokrąglone do pełnych złotych (art. 63 § 1 Ordynacji podatkowej);
 * podatek nigdy nie jest ujemny — przy stracie 0.
 */
function renderEtradeAnnualSummary(y) {
  const procUsd  = y.rsuUsd + y.esppProcUsd;
  const procPln  = y.rsuPln + y.esppProcPln;
  const costUsd  = y.esppCostUsd;
  const costPln  = y.esppCostPln;
  const taxUsd   = procUsd - costUsd;
  const taxPln   = procPln - costPln;

  return `
  <div class="annual-summary">
    <div class="annual-title">Podsumowanie roczne ${esc(y.year)} (do PIT-38)</div>
    <table class="annual-table">
      <thead>
        <tr><th></th><th>USD</th><th>PLN</th><th></th></tr>
      </thead>
      <tbody>
        <tr>
          <td>Przychód RSU</td>
          <td class="num">${fmt(y.rsuUsd)}</td>
          <td class="num">${fmt(y.rsuPln)}</td>
          <td></td>
        </tr>
        <tr>
          <td>Przychód ESPP</td>
          <td class="num">${fmt(y.esppProcUsd)}</td>
          <td class="num">${fmt(y.esppProcPln)}</td>
          <td></td>
        </tr>
        <tr>
          <td>Koszt uzyskania (ESPP)</td>
          <td class="num">${fmt(costUsd)}</td>
          <td class="num">${fmt(costPln)}</td>
          <td></td>
        </tr>
        <tr class="separator-row"><td colspan="4"></td></tr>
        <tr class="highlight-row">
          <td>Przychód łączny</td>
          <td class="num">${fmt(procUsd)}</td>
          <td class="num">${fmt(roundPln(procPln))}</td>
          <td class="note">← poz. 22 PIT-38 (do pełnych zł)</td>
        </tr>
        <tr class="highlight-row">
          <td>Koszty łączne</td>
          <td class="num">${fmt(costUsd)}</td>
          <td class="num">${fmt(roundPln(costPln))}</td>
          <td class="note">← poz. 23 PIT-38 (do pełnych zł)</td>
        </tr>
        <tr class="highlight-row">
          <td>Do opodatkowania</td>
          <td class="num">${fmt(taxUsd)}</td>
          <td class="num">${fmt(taxPln)}</td>
          <td class="note">← poz. 29 PIT-ZG</td>
        </tr>
        ${taxRowsHtml(taxPln, 3)}
      </tbody>
    </table>
  </div>`;
}

function renderResults(transactions, nbpRates) {
  const groups = groupBySaleDate(transactions); // klucz = data rozliczenia

  const byYear = new Map();
  const groupHtmlParts = [];

  for (const [taxIso, txns] of groups) {
    const { rate: saleRate } = nbpRates.get(taxIso);
    const year = taxIso.slice(0, 4);
    if (!byYear.has(year)) {
      byYear.set(year, {
        year,
        rsuUsd: 0, rsuPln: 0,
        esppProcUsd: 0, esppProcPln: 0,
        esppCostUsd: 0, esppCostPln: 0,
      });
    }
    const y = byYear.get(year);

    // Accumulate per-transaction to handle mixed RSU+ESPP groups correctly
    for (const t of txns) {
      const proceeds    = t['Total Proceeds'] ?? 0;
      const proceedsPln = proceeds * saleRate;

      if (t['Plan Type'] === 'ESPP') {
        y.esppProcUsd += proceeds;
        y.esppProcPln += proceedsPln;
        const costUsd     = t['Acquisition Cost'] ?? 0;
        const purchaseTaxIso = settlementDate(parseDateToIso(t['Purchase Date']));
        const { rate: costRate } = nbpRates.get(purchaseTaxIso);
        y.esppCostUsd += costUsd;
        y.esppCostPln += costUsd * costRate;
      } else {
        y.rsuUsd += proceeds;
        y.rsuPln += proceedsPln;
      }
    }

    groupHtmlParts.push(renderSaleGroup(taxIso, txns, nbpRates));
  }

  const years = [...byYear.values()].sort((a, b) => a.year.localeCompare(b.year));
  const annualHtml = years.map(renderEtradeAnnualSummary).join('');

  const esppProfitUsd = years.reduce((s, y) => s + y.esppProcUsd - y.esppCostUsd, 0);
  const esppProfitPln = years.reduce((s, y) => s + y.esppProcPln - y.esppCostPln, 0);
  const esppInfoHtml  = esppProfitUsd > 0 ? `
  <div class="espp-info">
    <p>💡 Dzięki uczestnictwie w programie ESPP zarobiłeś w tym roku:</p>
    <p class="profit-figure">
      ${fmt(esppProfitUsd)} USD = ${fmt(esppProfitPln)} PLN
      <span class="muted-text">(przed podatkiem)</span>
    </p>
    <p class="profit-figure">
      ${fmt(esppProfitPln - taxFromBase(esppProfitPln).tax)} PLN
      <span class="muted-text">(po podatku 19%)</span>
    </p>
  </div>` : '';

  document.getElementById('results').innerHTML =
    groupHtmlParts.join('') + annualHtml + esppInfoHtml;

  bindTaxInputs();
}

// ─────────────────────────────────────────────────────────────
// XTB rendering
// ─────────────────────────────────────────────────────────────

function renderXtbPositionsTable(positions, rates, currency, includeFees = true) {
  const showPln = currency !== 'PLN';

  const rows = positions.map((p, i) => {
    const costRate = rateFor(rates, currency, costTaxIso(p)).rate;
    return `<tr>
      <td class="num">${i + 1}</td>
      <td>${esc(p.instrument)}</td>
      <td>${esc(p.ticker)}</td>
      <td class="num">${fmt(p.volume, 3)}</td>
      <td>${fmtWithSettle(p.costIso, p.costSettleIso)}</td>
      ${showPln ? `<td class="num">${fmt(costRate, 4)}</td>` : ''}
      <td class="num">${fmt(posCostValue(p, includeFees))}</td>
      ${showPln ? `<td class="num">${fmt(posCostPln(p, rates, currency, includeFees))}</td>` : ''}
      <td class="num">${fmt(p.revenueValue)}</td>
      ${showPln ? `<td class="num">${fmt(posRevenuePln(p, rates, currency))}</td>` : ''}
    </tr>`;
  }).join('');

  const totVolume  = positions.reduce((s, p) => s + p.volume, 0);
  const totCost    = positions.reduce((s, p) => s + posCostValue(p, includeFees), 0);
  const totRevenue = positions.reduce((s, p) => s + p.revenueValue, 0);
  const totCostPln = positions.reduce(
    (s, p) => s + posCostPln(p, rates, currency, includeFees), 0);
  const totRevenuePln = positions.reduce(
    (s, p) => s + posRevenuePln(p, rates, currency), 0);

  return `<table class="transactions-table">
    <thead><tr>
      <th>Lp</th><th>Instrument</th><th>Ticker</th><th>Ilość</th>
      <th>Data kosztu</th>
      ${showPln ? '<th>Kurs kosztu</th>' : ''}
      <th>Koszt ${esc(currency)}</th>
      ${showPln ? '<th>Koszt PLN</th>' : ''}
      <th>Przychód ${esc(currency)}</th>
      ${showPln ? '<th>Przychód PLN</th>' : ''}
    </tr></thead>
    <tbody>${rows}</tbody>
    <tfoot><tr>
      <td></td><td></td><td></td>
      <td class="num">${fmt(totVolume, 3)}</td>
      <td></td>
      ${showPln ? '<td></td>' : ''}
      <td class="num">${fmt(totCost)}</td>
      ${showPln ? `<td class="num">${fmt(totCostPln)}</td>` : ''}
      <td class="num">${fmt(totRevenue)}</td>
      ${showPln ? `<td class="num">${fmt(totRevenuePln)}</td>` : ''}
    </tr></tfoot>
  </table>`;
}

function renderXtbSaleGroup(taxIso, positions, rates, currency, includeFees = true) {
  const showPln = currency !== 'PLN';
  const { rate: saleRate, effectiveDate: saleRateDate } =
    xtbRate(rates, currency, taxIso);

  let revenue = 0, revenuePln = 0, cost = 0, costPln = 0;
  for (const p of positions) {
    revenue += p.revenueValue;
    revenuePln += posRevenuePln(p, rates, currency);
    cost += posCostValue(p, includeFees);
    costPln += posCostPln(p, rates, currency, includeFees);
  }

  const categories = [...new Set(positions.map(p => p.category).filter(Boolean))]
    .sort().join(', ') || '?';

  const saleDates = [...new Set(positions.map(p => p.saleIso))].sort();
  const saleDateRow = saleDates.length === 1 && saleDates[0] !== taxIso
    ? `<div class="meta-row">
        <span class="meta-label">Data transakcji sprzedaży:</span>
        <span class="meta-value">${esc(formatDate(saleDates[0]))}</span>
       </div>`
    : '';

  const nbpSaleRow = showPln
    ? `<div class="meta-row">
        <span class="meta-label">Kurs NBP przychód (${esc(saleRateDate)}):</span>
        <span class="meta-value">${fmt(saleRate, 4)} PLN/${esc(currency)}</span>
       </div>`
    : '';

  return `
  <div class="sale-group xtb">
    <div class="sale-header">
      ${saleDateRow}
      <div class="meta-row">
        <span class="meta-label">Data rozliczenia (przychód):</span>
        <span class="meta-value">${esc(formatDate(taxIso))}</span>
      </div>
      <div class="meta-row">
        <span class="meta-label">Typ:</span>
        <span class="meta-value">
          <span class="type-badge xtb">${esc(categories)}</span>
        </span>
      </div>
      ${nbpSaleRow}
      <div class="meta-row">
        <span class="meta-label">Liczba pozycji:</span>
        <span class="meta-value">${positions.length}</span>
      </div>
    </div>

    <div class="table-wrap">
      ${renderXtbPositionsTable(positions, rates, currency, includeFees)}
    </div>

    <div class="group-summary">
      <table class="summary-subtable">
        <thead>
          <tr><th></th><th>${esc(currency)}</th>${showPln ? '<th>PLN</th>' : ''}<th></th></tr>
        </thead>
        <tbody>
          <tr>
            <td>Przychód (podatk.)</td>
            <td class="num">${fmt(revenue)}</td>
            ${showPln ? `<td class="num">${fmt(revenuePln)}</td>` : ''}
            <td></td>
          </tr>
          <tr>
            <td>Koszty uzyskania</td>
            <td class="num">${fmt(cost)}</td>
            ${showPln ? `<td class="num">${fmt(costPln)}</td>` : ''}
            <td class="note">(kursy NBP z dni poprzedzających rozliczenie zakupu${includeFees ? '; prowizja sprzedaży — rozliczenie sprzedaży' : ''})</td>
          </tr>
          <tr class="taxable-row">
            <td><strong>Do opodatkowania</strong></td>
            <td class="num"><strong>${fmt(revenue - cost)}</strong></td>
            ${showPln ? `<td class="num"><strong>${fmt(revenuePln - costPln)}</strong></td>` : ''}
            <td></td>
          </tr>
        </tbody>
      </table>
    </div>
  </div>`;
}

/**
 * Wiersze deklaracji PIT-38 wspólne dla wszystkich przepływów:
 * odliczenie strat z lat ubiegłych (art. 9 ust. 2 ustawy o PIT) oraz
 * podstawa i podatek zaokrąglone do pełnych złotych (art. 63 § 1
 * Ordynacji podatkowej). Pola z data-role przeliczają się na żywo
 * po wpisaniu straty (bindTaxInputs).
 */
function taxRowsHtml(taxablePln, valueColspan) {
  const t = taxFromBase(taxablePln);
  return `
    <tr class="loss-row">
      <td>Odliczenie strat z lat ubiegłych
        <div class="note">art. 9 ust. 2 ustawy o PIT: do 50% kwoty straty rocznie,
          nie więcej niż dochód roku, maks. przez 5 kolejnych lat</div></td>
      <td colspan="${valueColspan}">
        <input type="number" class="loss-input" min="0" step="0.01"
               data-taxable="${fmt(taxablePln, 4)}" placeholder="0,00"> PLN
        <div class="note" data-role="loss-note"></div>
      </td>
    </tr>
    <tr class="highlight-row">
      <td>Podstawa obliczenia podatku
        <div class="note">zaokrąglona do pełnych złotych (art. 63 § 1)</div></td>
      <td class="num" colspan="${valueColspan}" data-role="base">
        <strong>${fmt(t.base)} PLN</strong></td>
    </tr>
    <tr class="tax-final-row">
      <td>Podatek (19%)</td>
      <td class="num tax-amount" colspan="${valueColspan}" data-role="tax">${fmt(t.tax)} PLN</td>
    </tr>`;
}

/**
 * Live recalculation after the taxpayer enters losses carried forward
 * from previous years. DOM-dependent — a no-op outside the browser.
 */
function bindTaxInputs(root) {
  const scope = root || (typeof document !== 'undefined' ? document : null);
  if (!scope || typeof scope.querySelectorAll !== 'function') return;
  scope.querySelectorAll('.loss-input').forEach(input => {
    input.addEventListener('input', () => updateTaxRow(input));
  });
}

function updateTaxRow(input) {
  const table = input.closest ? input.closest('table') : null;
  if (!table || typeof table.querySelector !== 'function') return;
  const taxable = parseFloat(input.dataset.taxable) || 0;
  const wanted = Math.max(0, parseAmount(input.value));
  const { deduction, base, tax } = taxFromBase(taxable, wanted);

  const baseCell = table.querySelector('[data-role=base]');
  const taxCell = table.querySelector('[data-role=tax]');
  const noteCell = table.querySelector('[data-role=loss-note]');
  if (baseCell) baseCell.innerHTML = `<strong>${fmt(base)} PLN</strong>`;
  if (taxCell) taxCell.textContent = `${fmt(tax)} PLN`;
  if (noteCell) {
    noteCell.textContent = wanted > deduction + 0.005
      ? `Odliczono ${fmt(deduction)} PLN — odliczenie nie może przekroczyć dochodu roku.`
      : '';
  }
}

function renderXtbAnnualSummaries(years, currency) {
  const showPln = currency !== 'PLN';
  const valueColspan = showPln ? 3 : 2;

  return years.map(y => {
    const lossRow = y.taxablePln <= 0
      ? `<tr><td colspan="${showPln ? 4 : 3}" class="note">
           Strata w tym roku — nie powstaje obowiązek podatkowy. Możesz ją
           odnieść na lata kolejne (art. 9 ust. 2 ustawy o PIT).
         </td></tr>`
      : '';

    return `
    <div class="annual-summary">
      <div class="annual-title">Podsumowanie roczne ${esc(y.year)} (do PIT-38)</div>
      <table class="annual-table">
        <thead>
          <tr><th></th><th>${esc(currency)}</th>${showPln ? '<th>PLN</th>' : ''}<th></th></tr>
        </thead>
        <tbody>
          <tr>
            <td>Przychód (sprzedaż)</td>
            <td class="num">${fmt(y.revenue)}</td>
            ${showPln ? `<td class="num">${fmt(y.revenuePln)}</td>` : ''}
            <td></td>
          </tr>
          <tr>
            <td>Koszty uzyskania</td>
            <td class="num">${fmt(y.cost)}</td>
            ${showPln ? `<td class="num">${fmt(y.costPln)}</td>` : ''}
            <td></td>
          </tr>
          <tr class="separator-row"><td colspan="${showPln ? 4 : 3}"></td></tr>
          <tr class="highlight-row">
            <td>Przychód łączny</td>
            <td class="num">${fmt(y.revenue)}</td>
            ${showPln ? `<td class="num">${fmt(roundPln(y.revenuePln))}</td>` : ''}
            <td class="note">← poz. 22 PIT-38 (do pełnych zł)</td>
          </tr>
          <tr class="highlight-row">
            <td>Koszty łączne</td>
            <td class="num">${fmt(y.cost)}</td>
            ${showPln ? `<td class="num">${fmt(roundPln(y.costPln))}</td>` : ''}
            <td class="note">← poz. 23 PIT-38 (do pełnych zł)</td>
          </tr>
          <tr class="highlight-row">
            <td>Do opodatkowania</td>
            <td class="num">${fmt(y.taxable)}</td>
            ${showPln ? `<td class="num">${fmt(y.taxablePln)}</td>` : ''}
            <td class="note">← poz. 29 PIT-ZG</td>
          </tr>
          ${lossRow}
          ${taxRowsHtml(y.taxablePln, valueColspan)}
        </tbody>
      </table>
    </div>`;
  }).join('');
}

function renderXtbInterestInfo(interestOps, interestTaxOps, rates, currency) {
  if (interestOps.length === 0 && interestTaxOps.length === 0) return '';

  const showPln = currency !== 'PLN';
  const byYear = new Map();
  const add = (op, key) => {
    if (!op.iso) return;
    const year = op.iso.slice(0, 4);
    if (!byYear.has(year)) {
      byYear.set(year, { interest: 0, interestPln: 0, tax: 0, taxPln: 0 });
    }
    const y = byYear.get(year);
    const rate = xtbRate(rates, currency, op.iso).rate;
    y[key] += op.amount;
    y[key === 'tax' ? 'taxPln' : 'interestPln'] += op.amount * rate;
  };
  interestOps.forEach(op => add(op, 'interest'));
  interestTaxOps.forEach(op => add(op, 'tax'));

  const rows = [...byYear.entries()]
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([year, y]) => `<tr>
      <td>${esc(year)}</td>
      <td class="num">${fmt(y.interest)}</td>
      ${showPln ? `<td class="num">${fmt(y.interestPln)}</td>` : ''}
      <td class="num">${fmt(Math.abs(y.tax))}</td>
      ${showPln ? `<td class="num">${fmt(Math.abs(y.taxPln))}</td>` : ''}
    </tr>`).join('');

  return `
  <div class="xtb-info">
    <p>ℹ️ Odsetki od wolnych środków
       <span class="muted-text">(informacyjnie — XTB pobrało już od nich podatek 19%)</span></p>
    <table class="summary-subtable">
      <thead>
        <tr>
          <th>Rok</th><th>Odsetki ${esc(currency)}</th>
          ${showPln ? '<th>Odsetki PLN</th>' : ''}
          <th>Podatek pobrany ${esc(currency)}</th>
          ${showPln ? '<th>Podatek pobrany PLN</th>' : ''}
        </tr>
      </thead>
      <tbody>${rows}</tbody>
    </table>
    <p class="note">Odsetki nie zostały uwzględnione w rozliczeniu podatku powyżej.</p>
  </div>`;
}

function renderXtbResults(report, rates, includeFees = true) {
  const { currency, positions, interestOps, interestTaxOps } = report;
  const groups = xtbGroupBySaleDate(positions);

  const totalFees = positions.reduce((s, p) => s + posFees(p), 0);
  const feesHtml = totalFees > 0 ? `
  <div class="fees-toggle">
    <label>
      <input type="checkbox" id="xtbFeesToggle" ${includeFees ? 'checked' : ''}>
      Uwzględnij prowizje i opłaty z arkusza (Commission, Swap, Taxes):
      <strong>${fmt(totalFees)} ${esc(currency)}</strong>
    </label>
    <p class="note">Opłaty są doliczane do kosztów uzyskania i dzielone po równo na obie
      nogi transakcji (arkusz nie rozdziela ich na otwarcie/zamknięcie). Odznacz, jeśli
      w Twoim raporcie Purchase Value / Sale Value zawierają już prowizję.</p>
  </div>` : '';

  const groupHtml = [...groups.entries()]
    .map(([taxIso, ps]) =>
      renderXtbSaleGroup(taxIso, ps, rates, currency, includeFees))
    .join('');

  const annualHtml = renderXtbAnnualSummaries(
    xtbYearSummaries(positions, rates, currency, includeFees), currency);

  const interestHtml = renderXtbInterestInfo(
    interestOps, interestTaxOps, rates, currency);

  document.getElementById('results').innerHTML =
    feesHtml + groupHtml + annualHtml + interestHtml;

  bindTaxInputs();

  const toggle = document.getElementById('xtbFeesToggle');
  if (toggle && typeof toggle.addEventListener === 'function') {
    toggle.addEventListener('change', () =>
      renderXtbResults(report, rates, toggle.checked));
  }

  return groups;
}

// ─────────────────────────────────────────────────────────────
// Multi-broker support (IBKR, Trading 212, Revolut, eToro)
// ─────────────────────────────────────────────────────────────

/**
 * Parse an amount cell into a number. Tolerates currency prefixes
 * ("EUR 104.64"), thousand separators ("1,234.56" / "1.234,56"),
 * spaces and parenthesised negatives ("(123.45)").
 */
function parseAmount(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return val;

  let s = String(val).trim();
  const paren = /^\(.*\)$/.test(s);
  s = s.replace(/[\s\u00a0]/g, '');

  const lastComma = s.lastIndexOf(',');
  const lastDot = s.lastIndexOf('.');
  if (lastComma !== -1 && lastDot !== -1) {
    // Both separators present: the last one is the decimal separator.
    if (lastComma > lastDot) s = s.replace(/\./g, '').replace(',', '.');
    else s = s.replace(/,/g, '');
  } else if (lastComma !== -1) {
    // Only commas: "1,234" is thousands, "12,34" is decimal.
    s = /^-?\d{1,3}(,\d{3})+$/.test(s) ? s.replace(/,/g, '') : s.replace(',', '.');
  }

  s = s.replace(/[^\d.-]/g, '');
  const n = parseFloat(s);
  if (!Number.isFinite(n)) return 0;
  return paren ? -Math.abs(n) : n;
}

/**
 * Convert any date cell to an ISO "YYYY-MM-DD" string. Handles JS Date
 * objects, Excel serials, ISO timestamps ("2025-01-06T09:02:14.772Z"),
 * "YYYY-MM-DD, HH:MM:SS" (IBKR) and E*TRADE-style "MM/DD/YYYY".
 */
function parseDateAny(val) {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date) return val.toISOString().slice(0, 10);
  if (typeof val === 'number') return excelSerialToIso(val);

  const s = String(val).trim();
  if (!s || s === '--') return null;

  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return iso[0];
  return parseDateToIso(val);
}

/**
 * Like parseDateAny(), but keeps the time part when present and returns
 * a sortable "YYYY-MM-DD HH:MM:SS" string (used to order same-day legs).
 */
function parseTimeAny(val) {
  const iso = parseDateAny(val);
  if (!iso) return null;
  const m = String(val ?? '').match(/(\d{2}):(\d{2}):(\d{2})/);
  return m ? `${iso} ${m[0]}` : iso;
}

/** Normalise a currency code; GBX (pence) becomes GBP. */
function normCurrency(val) {
  const s = String(val ?? '').trim().toUpperCase();
  if (s === 'GBX') return 'GBP';
  return /^[A-Z]{3}$/.test(s) ? s : 'USD';
}

// ─── FIFO matching of trade legs ─────────────────────────────

/**
 * Match trade legs into closed positions using FIFO per instrument.
 * Each leg: { instrument, ticker, category, currency, iso, ts, qty
 * (signed: +buy / -sell), value (abs gross amount in currency), fee,
 * settleIso (optional explicit settlement date — IBKR "Settle Date") }.
 *
 * Returns positions in the same model shape as the XTB report:
 *   costValue / costIso    — purchase leg (koszt uzyskania),
 *   revenueValue / saleIso — sale leg (przychód),
 *   buyFeeValue            — prowizja nogi zakupu (kurs z dnia zakupu),
 *   saleFeeValue           — prowizja nogi sprzedaży (kurs z dnia sprzedaży).
 * Legs left open at the end are ignored — they are not taxable events yet.
 */
function matchLegsFifo(legs) {
  const byKey = new Map();
  const sorted = [...legs].sort((a, b) =>
    String(a.ts || a.iso).localeCompare(String(b.ts || b.iso)));
  for (const leg of sorted) {
    const key = `${leg.ticker || leg.instrument}|${leg.currency}`;
    if (!byKey.has(key)) byKey.set(key, []);
    byKey.get(key).push(leg);
  }

  const positions = [];
  for (const key of byKey.keys()) {
    positions.push(...matchInstrumentLegs(byKey.get(key)));
  }
  positions.sort((a, b) => a.saleIso.localeCompare(b.saleIso));
  return positions;
}

function matchInstrumentLegs(legs) {
  const positions = [];
  const longLots = [];  // open buys:  { iso, settleIso, qty, perShare, feePerShare }
  const shortLots = []; // open shorts: { iso, settleIso, qty, perShare, feePerShare }
  const EPS = 1e-9;

  for (const leg of legs) {
    let qty = Math.abs(Number(leg.qty) || 0);
    if (qty <= EPS) continue;
    const perShare = leg.value / qty;
    const feePerShare = (leg.fee || 0) / qty;
    const settleIso = leg.settleIso || null;
    const base = {
      instrument: leg.instrument, ticker: leg.ticker,
      category: leg.category, currency: leg.currency,
    };

    if (leg.qty > 0) {
      // Buy: close short lots first (FIFO), the rest becomes a long lot.
      while (qty > EPS && shortLots.length) {
        const lot = shortLots[0];
        const take = Math.min(qty, lot.qty);
        positions.push({
          ...base,
          type: 'SELL', // short position: the sale happened first
          volume: take,
          saleIso: lot.iso,
          saleSettleIso: lot.settleIso,
          revenueValue: lot.perShare * take,
          costIso: leg.iso,
          costSettleIso: settleIso,
          costValue: perShare * take,
          buyFeeValue: feePerShare * take,
          saleFeeValue: lot.feePerShare * take,
        });
        lot.qty -= take;
        qty -= take;
        if (lot.qty <= EPS) shortLots.shift();
      }
      if (qty > EPS) {
        longLots.push({ iso: leg.iso, settleIso, qty, perShare, feePerShare });
      }
    } else {
      // Sell: close long lots first (FIFO), the rest becomes a short lot.
      while (qty > EPS && longLots.length) {
        const lot = longLots[0];
        const take = Math.min(qty, lot.qty);
        positions.push({
          ...base,
          type: 'BUY', // long position: bought first, sold now
          volume: take,
          saleIso: leg.iso,
          saleSettleIso: settleIso,
          revenueValue: perShare * take,
          costIso: lot.iso,
          costSettleIso: lot.settleIso,
          costValue: lot.perShare * take,
          buyFeeValue: lot.feePerShare * take,
          saleFeeValue: feePerShare * take,
        });
        lot.qty -= take;
        qty -= take;
        if (lot.qty <= EPS) longLots.shift();
      }
      if (qty > EPS) {
        shortLots.push({ iso: leg.iso, settleIso, qty, perShare, feePerShare });
      }
    }
  }

  for (const p of positions) {
    p.profit = p.revenueValue - posCostValue(p);
  }
  return positions;
}

// ─── Interactive Brokers (Activity Statement, CSV) ───────────

/** True if the rows look like an IBKR Activity Statement (sectioned CSV). */
function isIbkrRows(rows) {
  const sections = new Set(rows.map(r => String(r[0] ?? '').trim()));
  return sections.has('Trades') &&
    (sections.has('Statement') || sections.has('Account Information'));
}

/**
 * Parse IBKR Activity Statement rows (first column = section name,
 * second column = row type: Header/Data/SubTotal/Total). Reads the
 * Trades section (Order/Trade rows; Closed Lot rows repeat fills at lot
 * level and are skipped to avoid double counting) plus Dividends and
 * Withholding Tax sections (informational only).
 */
function readIbkrRows(rows) {
  const legs = [];
  const dividendOps = [];
  const dividendTaxOps = [];
  let section = null;
  let header = null;

  for (const row of rows) {
    const sec = String(row[0] ?? '').trim();
    const rowType = String(row[1] ?? '').trim();
    if (!sec && !rowType) continue;

    if (rowType === 'Header') {
      section = sec;
      header = row.slice(2).map(h => String(h ?? '').trim());
      continue;
    }
    if (rowType !== 'Data' || sec !== section || !header) continue;

    const rec = {};
    header.forEach((h, i) => { rec[h] = row[i + 2] ?? null; });

    if (sec === 'Trades') {
      const disc = String(rec['DataDiscriminator'] ?? '').toLowerCase();
      if (disc.includes('closed') || disc === 'summary' || disc === 'lot') continue;

      const category = String(rec['Asset Category'] ?? '').trim();
      // Options/futures/forex use multipliers — out of scope.
      if (category && !/^(stocks?|etfs?)$/i.test(category)) continue;

      const ticker = String(rec['Symbol'] ?? '').trim();
      const iso = parseDateAny(rec['Date/Time']);
      const qty = parseAmount(rec['Quantity']);
      const price = parseAmount(rec['T. Price']);
      const fee = Math.abs(parseAmount(rec['Comm/Fee']));
      const bs = String(rec['Buy/Sell'] ?? '').trim().toLowerCase();
      const sign = bs ? (bs.startsWith('b') ? 1 : -1) : Math.sign(qty);
      if (!iso || !sign) continue;

      legs.push({
        instrument: ticker,
        ticker,
        category: category || 'Akcje',
        currency: normCurrency(rec['Currency'] ?? 'USD'),
        iso,
        ts: parseTimeAny(rec['Date/Time']),
        // IBKR reports the settlement date explicitly — it wins over the
        // T+2/T+1 setting (art. 17 ust. 1ab pkt 1 ustawy o PIT).
        settleIso: parseDateAny(rec['Settle Date']) || null,
        qty: sign * Math.abs(qty),
        value: Math.abs(qty) * price,
        fee,
      });
    } else if (sec === 'Dividends' || sec === 'Withholding Tax') {
      const iso = parseDateAny(rec['Date'] ?? rec['Pay Date'] ?? rec['Report Date']);
      const currency = normCurrency(rec['Currency'] ?? 'USD');
      const amount = Math.abs(parseAmount(rec['Amount']));
      if (!iso || !amount) continue;
      if (sec === 'Dividends') {
        dividendOps.push({ iso, amount, currency });
      } else {
        dividendTaxOps.push({ iso, amount, currency });
      }
    }
  }

  return {
    broker: 'IBKR',
    positions: matchLegsFifo(legs),
    dividendOps,
    dividendTaxOps,
    interestOps: [],
  };
}

// ─── Trading 212 (History export, CSV) ───────────────────────

/** True if the rows look like a Trading 212 history export. */
function isT212Rows(rows) {
  return rows.slice(0, 5).some(r =>
    r.some(c => String(c ?? '').trim().toLowerCase() === 'action') &&
    r.some(c => /price\s*\/\s*share/i.test(String(c ?? ''))));
}

/**
 * Parse a Trading 212 history export (one row per event, "Action"
 * column decides the row kind). Column sets vary between exports, so
 * columns are located by name. GBX (pence) prices are converted to GBP.
 */
function readT212Rows(rows) {
  const hIdx = rows.findIndex(r =>
    r.some(c => String(c ?? '').trim().toLowerCase() === 'action'));
  if (hIdx === -1) {
    throw new Error('Nie znaleziono nagłówka eksportu Trading 212');
  }

  const headers = rows[hIdx].map(h => String(h ?? '').trim());
  const col = (...names) =>
    headers.findIndex(h => names.includes(h.toLowerCase()));
  const colRe = (re) => headers.findIndex(h => re.test(h.toLowerCase()));

  const cAction = col('action');
  const cTime = col('time');
  const cTicker = col('ticker');
  const cName = col('name');
  const cShares = col('no. of shares');
  const cPrice = col('price / share');
  const cPriceCur = colRe(/^currency\s*\(price/);
  const cTotal = colRe(/^total/);
  const cTotalCur = colRe(/^currency\s*\(total/);
  const cWithhold = colRe(/withholding tax/);
  const feeCols = headers
    .map((h, i) => ({ h: h.toLowerCase(), i }))
    .filter(x => /^(charge amount|transaction fee|finra fee|stamp duty)/.test(x.h));

  const legs = [];
  const dividendOps = [];
  const dividendTaxOps = [];
  const interestOps = [];

  for (const row of rows.slice(hIdx + 1)) {
    const action = String(row[cAction] ?? '').trim().toLowerCase();
    if (!action) continue;

    const iso = parseDateAny(row[cTime]);
    const curRaw = String(row[cPriceCur] ?? row[cTotalCur] ?? 'USD').trim().toUpperCase();
    const pence = curRaw === 'GBX';
    const currency = normCurrency(curRaw);
    const scale = pence ? 100 : 1;
    const total = parseAmount(row[cTotal]) / scale;

    if (/\bbuy\b|buy$/.test(action) && !/sell/.test(action)) {
      const shares = parseAmount(row[cShares]);
      if (!iso || !shares) continue;
      const fee = feeCols.reduce(
        (s, f) => s + Math.abs(parseAmount(row[f.i])) / scale, 0);
      legs.push({
        instrument: String(row[cName] ?? row[cTicker] ?? '').trim(),
        ticker: String(row[cTicker] ?? '').trim(),
        category: 'Akcje',
        currency, iso, ts: parseTimeAny(row[cTime]),
        qty: shares,
        value: shares * parseAmount(row[cPrice]) / scale,
        fee,
      });
    } else if (/sell/.test(action)) {
      const shares = parseAmount(row[cShares]);
      if (!iso || !shares) continue;
      const fee = feeCols.reduce(
        (s, f) => s + Math.abs(parseAmount(row[f.i])) / scale, 0);
      legs.push({
        instrument: String(row[cName] ?? row[cTicker] ?? '').trim(),
        ticker: String(row[cTicker] ?? '').trim(),
        category: 'Akcje',
        currency, iso, ts: parseTimeAny(row[cTime]),
        qty: -shares,
        value: shares * parseAmount(row[cPrice]) / scale,
        fee,
      });
    } else if (/dividend/.test(action)) {
      const tax = cWithhold >= 0 ? Math.abs(parseAmount(row[cWithhold])) / scale : 0;
      if (!iso) continue;
      dividendOps.push({ iso, amount: Math.abs(total) + tax, currency });
      if (tax) dividendTaxOps.push({ iso, amount: tax, currency });
    } else if (/interest/.test(action)) {
      if (!iso) continue;
      interestOps.push({ iso, amount: Math.abs(total), currency });
    }
    // Deposits, withdrawals, currency conversions etc. — not tax events.
  }

  return {
    broker: 'Trading 212',
    positions: matchLegsFifo(legs),
    dividendOps,
    dividendTaxOps,
    interestOps,
  };
}

// ─── Revolut (Brokerage account statement, CSV/XLSX) ─────────

/** True if the rows look like a Revolut brokerage account statement. */
function isRevolutRows(rows) {
  return rows.slice(0, 5).some(r =>
    r.some(c => /price per share/i.test(String(c ?? ''))) &&
    r.some(c => /total amount/i.test(String(c ?? ''))));
}

/**
 * Parse a Revolut brokerage account statement (one row per operation,
 * "Type" column: "BUY - MARKET", "SELL - LIMIT", "DIVIDEND", …).
 */
function readRevolutRows(rows) {
  const hIdx = rows.findIndex(r =>
    r.some(c => /price per share/i.test(String(c ?? ''))));
  if (hIdx === -1) {
    throw new Error('Nie znaleziono nagłówka wyciągu Revolut');
  }

  const headers = rows[hIdx].map(h => String(h ?? '').trim());
  const col = (...names) =>
    headers.findIndex(h => names.includes(h.toLowerCase()));

  const cDate = col('date');
  const cTicker = col('ticker');
  const cType = col('type');
  const cQty = col('quantity');
  const cPrice = col('price per share');
  const cTotal = col('total amount');
  const cCur = col('currency');
  const cFees = col('fees');
  const cTaxes = col('taxes');

  const legs = [];
  const dividendOps = [];
  const dividendTaxOps = [];
  const interestOps = [];

  for (const row of rows.slice(hIdx + 1)) {
    const type = String(row[cType] ?? '').trim().toUpperCase();
    if (!type) continue;

    const iso = parseDateAny(row[cDate]);
    const currency = normCurrency(row[cCur] ?? 'USD');
    const ticker = String(row[cTicker] ?? '').trim();
    const qty = parseAmount(row[cQty]);
    const value = qty
      ? qty * parseAmount(row[cPrice])
      : Math.abs(parseAmount(row[cTotal]));
    const fee = cFees >= 0 ? Math.abs(parseAmount(row[cFees])) : 0;

    if (type.startsWith('BUY')) {
      if (!iso || !qty) continue;
      legs.push({
        instrument: ticker, ticker, category: 'Akcje',
        currency, iso, ts: parseTimeAny(row[cDate]),
        qty, value, fee,
      });
    } else if (type.startsWith('SELL')) {
      if (!iso || !qty) continue;
      legs.push({
        instrument: ticker, ticker, category: 'Akcje',
        currency, iso, ts: parseTimeAny(row[cDate]),
        qty: -qty, value, fee,
      });
    } else if (type.includes('DIVIDEND')) {
      const tax = cTaxes >= 0 ? Math.abs(parseAmount(row[cTaxes])) : 0;
      if (!iso) continue;
      dividendOps.push({
        iso, amount: Math.abs(parseAmount(row[cTotal])) + tax, currency,
      });
      if (tax) dividendTaxOps.push({ iso, amount: tax, currency });
    } else if (type.includes('INTEREST')) {
      if (!iso) continue;
      interestOps.push({
        iso, amount: Math.abs(parseAmount(row[cTotal])), currency,
      });
    }
    // CASH TOP-UP, CASH WITHDRAWAL, CUSTODY FEE, transfers — skipped.
  }

  return {
    broker: 'Revolut',
    positions: matchLegsFifo(legs),
    dividendOps,
    dividendTaxOps,
    interestOps,
  };
}

// ─── eToro (Account Statement, XLSX/XLSM) ────────────────────

/** True if the workbook looks like an eToro account statement. */
function isEtoroWorkbook(workbook) {
  const names = workbook.SheetNames.map(n => n.trim().toLowerCase());
  return names.includes('account activity') ||
    names.includes('financial summary') ||
    (names.includes('account summary') && names.includes('closed positions'));
}

/** Detect the eToro account base currency (statements are usually USD). */
function etoroCurrency(workbook) {
  const ws = xtbSheet(workbook, 'account summary');
  if (ws) {
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
    for (const r of rows) {
      for (let i = 0; i < r.length - 1; i++) {
        const label = String(r[i] ?? '').trim().toLowerCase();
        if (/currency/.test(label)) {
          const m = String(r[i + 1] ?? '').trim().match(/^[A-Za-z]{3}$/);
          if (m) return m[0].toUpperCase();
        }
      }
    }
  }
  return 'USD';
}

/**
 * Parse an eToro account statement. "Closed Positions" gives complete
 * open/close pairs (no FIFO needed). Direction "Buy" is a long position
 * (cost at open date, revenue at close date), "Sell" is a short one.
 * Leverage > 1 marks CFDs. The Dividends sheet is informational.
 */
function readEtoroReport(workbook) {
  const closedWs = xtbSheet(workbook, 'closed positions');
  if (!closedWs) {
    throw new Error('Nie znaleziono arkusza "Closed Positions" w pliku eToro');
  }

  const rows = XLSX.utils.sheet_to_json(closedWs, {
    header: 1, raw: true, defval: null,
  });
  const hIdx = rows.findIndex(r =>
    r.some(c => /position\s*id|open\s*rate|open\s*date/i.test(String(c ?? ''))));
  if (hIdx === -1) {
    throw new Error('Nie znaleziono nagłówka arkusza "Closed Positions" (eToro)');
  }

  const headers = rows[hIdx].map(h => String(h ?? '').trim());
  const colRe = (re) => headers.findIndex(h => re.test(h.toLowerCase()));
  const cInstrument = colRe(/^instrument/);
  const cDirection = colRe(/^direction/);
  const cUnits = colRe(/^size|units/);
  const cAmount = colRe(/^amount$|invested/);
  const cOpenDate = colRe(/^open date|^opened/);
  const cCloseDate = colRe(/^close date|^closed/);
  const cOpenRate = colRe(/^open rate/);
  const cCloseRate = colRe(/^close rate/);
  const cLeverage = colRe(/^leverage/);
  const cProfit = colRe(/^profit/);

  const currency = etoroCurrency(workbook);
  const positions = [];

  for (const row of rows.slice(hIdx + 1)) {
    const instrument = String(row[cInstrument] ?? '').trim();
    if (!instrument || /^(total|profit\/loss)$/i.test(instrument)) continue;

    const openIso = parseDateAny(row[cOpenDate]);
    const closeIso = parseDateAny(row[cCloseDate]);
    if (!openIso || !closeIso) continue; // open position — no tax event yet

    const openRate = parseAmount(row[cOpenRate]);
    const closeRate = parseAmount(row[cCloseRate]);
    let units = cUnits >= 0 ? parseAmount(row[cUnits]) : 0;
    if (!units && cAmount >= 0 && openRate) {
      units = parseAmount(row[cAmount]) / openRate; // legacy "Amount" exports
    }
    if (!units) continue;

    const isShort = String(row[cDirection] ?? '').trim().toLowerCase().startsWith('s');
    const leverage = cLeverage >= 0 ? parseAmount(row[cLeverage]) : 1;

    positions.push({
      instrument,
      ticker: instrument,
      category: leverage > 1 ? 'CFD' : 'Akcje',
      type: isShort ? 'SELL' : 'BUY',
      currency,
      volume: units,
      // Long: buy at open, sell at close. Short: the other way round.
      costValue: (isShort ? closeRate : openRate) * units,
      revenueValue: (isShort ? openRate : closeRate) * units,
      costIso: isShort ? closeIso : openIso,
      saleIso: isShort ? openIso : closeIso,
      profit: cProfit >= 0 ? parseAmount(row[cProfit]) : 0,
    });
  }

  const dividendOps = [];
  const dividendTaxOps = [];
  const divWs = xtbSheet(workbook, 'dividends');
  if (divWs) {
    const dRows = XLSX.utils.sheet_to_json(divWs, {
      header: 1, raw: true, defval: null,
    });
    const dh = dRows.findIndex(r =>
      r.some(c => /net amount|gross amount|withholding/i.test(String(c ?? ''))));
    if (dh !== -1) {
      const dHeaders = dRows[dh].map(h => String(h ?? '').trim());
      const dCol = (re) => dHeaders.findIndex(h => re.test(h.toLowerCase()));
      const dDate = dCol(/date/);
      const dGross = dCol(/gross amount/);
      const dNet = dCol(/net amount/);
      const dTax = dCol(/withholding/);
      for (const row of dRows.slice(dh + 1)) {
        const iso = parseDateAny(row[dDate]);
        if (!iso) continue;
        const net = dNet >= 0 ? parseAmount(row[dNet]) : 0;
        const tax = dTax >= 0 ? Math.abs(parseAmount(row[dTax])) : 0;
        const gross = dGross >= 0 ? parseAmount(row[dGross]) : net + tax;
        if (!gross && !tax) continue;
        if (gross) dividendOps.push({ iso, amount: gross, currency });
        if (tax) dividendTaxOps.push({ iso, amount: tax, currency });
      }
    }
  }

  return {
    broker: 'eToro',
    positions,
    dividendOps,
    dividendTaxOps,
    interestOps: [],
  };
}

// ─── Multi-currency NBP rates ────────────────────────────────

/**
 * NBP rate for one transaction. Handles both rate maps: legacy ones
 * keyed by ISO date (single-currency flows) and multi-currency maps
 * keyed "CUR|ISO". PLN amounts need no conversion (rate 1).
 */
function rateFor(rates, currency, iso) {
  const cur = String(currency ?? 'USD').toUpperCase();
  if (cur === 'PLN') return { rate: 1, effectiveDate: null };
  const entry = rates.get(`${cur}|${iso}`) ?? rates.get(iso);
  if (!entry) throw new Error(`Brak kursu NBP dla daty ${iso}`);
  return entry;
}

/**
 * Fetch NBP rates for [{ iso, currency }] entries (non-PLN only).
 * Currencies are fetched independently using the same chunked range
 * queries as the single-currency flow. Returns a Map keyed "CUR|ISO"
 * → { rate, effectiveDate }. onProgress(iso, cur, result) per lookup.
 */
async function fetchNbpRatesMulti(entries, onProgress) {
  const byCur = new Map();
  for (const e of entries) {
    const cur = String(e.currency ?? 'USD').toUpperCase();
    if (cur === 'PLN' || !e.iso) continue;
    if (!byCur.has(cur)) byCur.set(cur, new Set());
    byCur.get(cur).add(e.iso);
  }

  const ratesMap = new Map();
  for (const [cur, isoSet] of byCur) {
    const dates = [...isoSet].sort();
    const available = await fetchNbpRateRange(
      cur.toLowerCase(),
      subtractDays(dates[0], 7),
      dates[dates.length - 1],
    );
    for (const iso of isoSet) {
      const entry = findPrevBusinessRate(available, iso);
      if (!entry) {
        throw new Error(
          `Nie udało się pobrać kursu NBP dla daty ${iso} (sprawdzono 7 dni wstecz)`);
      }
      const result = { rate: entry.mid, effectiveDate: entry.effectiveDate };
      ratesMap.set(`${cur}|${iso}`, result);
      if (onProgress) onProgress(iso, cur, result);
    }
  }
  return ratesMap;
}

// ─── Broker summaries & rendering ────────────────────────────

/**
 * Per-tax-year summary for multi-currency positions: PLN totals for
 * PIT-38 plus per-currency subtotals. Each side is converted at the NBP
 * rate of its own tax date (revenue — sale settlement date, cost —
 * purchase settlement date, sale-leg fee — sale rate). Podstawa i podatek
 * są zaokrąglone do pełnych złotych (art. 63 § 1 Ordynacji podatkowej).
 */
function brokerYearSummaries(positions, rates, includeFees = true) {
  const byYear = new Map();
  for (const p of positions) {
    const year = saleTaxIso(p).slice(0, 4);
    if (!byYear.has(year)) {
      byYear.set(year, {
        year, revenuePln: 0, costPln: 0, feesPln: 0, byCurrency: new Map(),
      });
    }
    const y = byYear.get(year);
    y.revenuePln += posRevenuePln(p, rates);
    y.costPln += posCostPln(p, rates, p.currency, includeFees);
    y.feesPln += (p.buyFeeValue || 0) * rateFor(rates, p.currency, costTaxIso(p)).rate
      + (p.saleFeeValue || 0) * rateFor(rates, p.currency, saleTaxIso(p)).rate;
    const c = y.byCurrency.get(p.currency) ?? { revenue: 0, cost: 0 };
    c.revenue += p.revenueValue;
    c.cost += posCostValue(p, includeFees);
    y.byCurrency.set(p.currency, c);
  }

  return [...byYear.values()]
    .sort((a, b) => a.year.localeCompare(b.year))
    .map(y => {
      const taxablePln = y.revenuePln - y.costPln;
      const t = taxFromBase(taxablePln);
      return {
        ...y,
        taxablePln,
        basePln: t.base,
        taxPln: t.tax,
      };
    });
}

/** Per-currency totals of a position group: Map<currency, {revenue, cost}>. */
function brokerCurrencyTotals(positions) {
  const totals = new Map();
  for (const p of positions) {
    const c = totals.get(p.currency) ?? { revenue: 0, cost: 0 };
    c.revenue += p.revenueValue;
    c.cost += posCostValue(p);
    totals.set(p.currency, c);
  }
  return totals;
}

function renderBrokerPositionsTable(positions, rates) {
  const rows = positions.map((p, i) => {
    return `<tr>
      <td class="num">${i + 1}</td>
      <td>${esc(p.instrument)}</td>
      <td>${esc(p.ticker)}</td>
      <td class="num">${fmt(p.volume, 3)}</td>
      <td>${esc(p.currency)}</td>
      <td>${fmtWithSettle(p.costIso, p.costSettleIso)}</td>
      <td class="num">${fmt(posCostValue(p))}</td>
      <td class="num">${fmt(posCostPln(p, rates))}</td>
      <td>${fmtWithSettle(p.saleIso, p.saleSettleIso)}</td>
      <td class="num">${fmt(p.revenueValue)}</td>
      <td class="num">${fmt(posRevenuePln(p, rates))}</td>
    </tr>`;
  }).join('');

  const totVolume = positions.reduce((s, p) => s + p.volume, 0);
  const totCostPln = positions.reduce((s, p) => s + posCostPln(p, rates), 0);
  const totRevenuePln = positions.reduce((s, p) => s + posRevenuePln(p, rates), 0);

  return `<table class="transactions-table">
    <thead><tr>
      <th>Lp</th><th>Instrument</th><th>Ticker</th><th>Ilość</th><th>Waluta</th>
      <th>Data kosztu</th><th>Koszt</th><th>Koszt PLN</th>
      <th>Data sprzedaży</th><th>Przychód</th><th>Przychód PLN</th>
    </tr></thead>
    <tbody>${rows}</tbody>
    <tfoot><tr>
      <td></td><td></td><td></td>
      <td class="num">${fmt(totVolume, 3)}</td>
      <td></td><td></td><td></td>
      <td class="num">${fmt(totCostPln)}</td>
      <td></td><td></td>
      <td class="num">${fmt(totRevenuePln)}</td>
    </tr></tfoot>
  </table>`;
}

/** Summary/annual table header: one column per currency + PLN. */
function brokerCurHeader(totals) {
  const curs = [...totals.keys()].sort();
  return curs.map(c => `<th>${esc(c)}</th>`).join('') + '<th>PLN</th>';
}

/** Row cells: per-currency values from totals + one PLN value. */
function brokerCurCells(totals, field, plnValue) {
  const curs = [...totals.keys()].sort();
  return curs.map(c =>
    `<td class="num">${fmt(totals.get(c)[field])}</td>`).join('') +
    `<td class="num">${fmt(plnValue)}</td>`;
}

function renderBrokerSaleGroup(taxIso, positions, rates) {
  const totals = brokerCurrencyTotals(positions);
  const { rate: saleRate, effectiveDate: saleRateDate } =
    rateFor(rates, positions[0].currency, taxIso);

  let revenuePln = 0, costPln = 0;
  for (const p of positions) {
    revenuePln += posRevenuePln(p, rates);
    costPln += posCostPln(p, rates);
  }

  const categories = [...new Set(positions.map(p => p.category).filter(Boolean))]
    .sort().join(', ') || '?';

  const saleDates = [...new Set(positions.map(p => p.saleIso))].sort();
  const saleDateRow = saleDates.length === 1 && saleDates[0] !== taxIso
    ? `<div class="meta-row">
        <span class="meta-label">Data transakcji sprzedaży:</span>
        <span class="meta-value">${esc(formatDate(saleDates[0]))}</span>
       </div>`
    : '';

  const singleCur = totals.size === 1 ? positions[0].currency : null;
  const nbpSaleRow = singleCur && singleCur !== 'PLN'
    ? `<div class="meta-row">
        <span class="meta-label">Kurs NBP przychód (${esc(saleRateDate)}):</span>
        <span class="meta-value">${fmt(saleRate, 4)} PLN/${esc(singleCur)}</span>
       </div>`
    : '';

  return `
  <div class="sale-group xtb">
    <div class="sale-header">
      ${saleDateRow}
      <div class="meta-row">
        <span class="meta-label">Data rozliczenia (przychód):</span>
        <span class="meta-value">${esc(formatDate(taxIso))}</span>
      </div>
      <div class="meta-row">
        <span class="meta-label">Typ:</span>
        <span class="meta-value">
          <span class="type-badge xtb">${esc(categories)}</span>
        </span>
      </div>
      ${nbpSaleRow}
      <div class="meta-row">
        <span class="meta-label">Liczba pozycji:</span>
        <span class="meta-value">${positions.length}</span>
      </div>
    </div>

    <div class="table-wrap">
      ${renderBrokerPositionsTable(positions, rates)}
    </div>

    <div class="group-summary">
      <table class="summary-subtable">
        <thead>
          <tr><th></th>${brokerCurHeader(totals)}<th></th></tr>
        </thead>
        <tbody>
          <tr>
            <td>Przychód (podatk.)</td>
            ${brokerCurCells(totals, 'revenue', revenuePln)}
            <td></td>
          </tr>
          <tr>
            <td>Koszty uzyskania</td>
            ${brokerCurCells(totals, 'cost', costPln)}
            <td class="note">(kursy NBP z dni poprzedzających rozliczenie zakupu; prowizja sprzedaży — rozliczenie sprzedaży)</td>
          </tr>
          <tr class="taxable-row">
            <td><strong>Do opodatkowania</strong></td>
            ${[...totals.keys()].sort().map(c =>
              `<td class="num"><strong>${fmt(totals.get(c).revenue - totals.get(c).cost)}</strong></td>`
            ).join('')}
            <td class="num"><strong>${fmt(revenuePln - costPln)}</strong></td>
            <td></td>
          </tr>
        </tbody>
      </table>
    </div>
  </div>`;
}

function renderBrokerAnnualSummaries(years) {
  return years.map(y => {
    const totals = y.byCurrency;
    const curs = [...totals.keys()].sort();
    const valueColspan = curs.length + 2;
    const lossRow = y.taxablePln <= 0
      ? `<tr><td colspan="${valueColspan}" class="note">
           Strata w tym roku — nie powstaje obowiązek podatkowy. Możesz ją
           odnieść na lata kolejne (art. 9 ust. 2 ustawy o PIT).
         </td></tr>`
      : '';

    return `
    <div class="annual-summary">
      <div class="annual-title">Podsumowanie roczne ${esc(y.year)} (do PIT-38)</div>
      <table class="annual-table">
        <thead>
          <tr><th></th>${brokerCurHeader(totals)}<th></th></tr>
        </thead>
        <tbody>
          <tr>
            <td>Przychód (sprzedaż)</td>
            ${brokerCurCells(totals, 'revenue', y.revenuePln)}
            <td></td>
          </tr>
          <tr>
            <td>Koszty uzyskania</td>
            ${brokerCurCells(totals, 'cost', y.costPln)}
            <td></td>
          </tr>
          <tr class="separator-row"><td colspan="${valueColspan}"></td></tr>
          <tr class="highlight-row">
            <td>Przychód łączny</td>
            ${brokerCurCells(totals, 'revenue', roundPln(y.revenuePln))}
            <td class="note">← poz. 22 PIT-38 (do pełnych zł)</td>
          </tr>
          <tr class="highlight-row">
            <td>Koszty łączne</td>
            ${brokerCurCells(totals, 'cost', roundPln(y.costPln))}
            <td class="note">← poz. 23 PIT-38 (do pełnych zł)</td>
          </tr>
          <tr class="highlight-row">
            <td>Do opodatkowania</td>
            ${[...totals.keys()].sort().map(c =>
              `<td class="num">${fmt(totals.get(c).revenue - totals.get(c).cost)}</td>`
            ).join('')}
            <td class="num"><strong>${fmt(y.taxablePln)}</strong></td>
            <td class="note">← poz. 29 PIT-ZG</td>
          </tr>
          ${lossRow}
          ${taxRowsHtml(y.taxablePln, valueColspan)}
        </tbody>
      </table>
    </div>`;
  }).join('');
}

/**
 * Dividends, withholding tax and the Polish tax top-up ("dopłata").
 * Podatek należny: 19% od przychodu (kwota brutto dywidendy). Podatek
 * zapłacony za granicą odlicza się tylko do wysokości podatku należnego
 * (art. 30a ust. 5 i 9 ustawy o PIT) — przy stawce niższej niż 19%
 * (np. 15% w USA) powstaje różnica do dopłaty. Podstawy i podatki
 * zaokrągla się do pełnych groszy w górę (art. 63 § 1a Ordynacji
 * podatkowej).
 */
function dividendTopUp(dividendsPln, whtPln) {
  const base = roundUpGrosze(dividendsPln);
  const due = roundUpGrosze(base * TAX_RATE);
  const topUp = roundUpGrosze(Math.max(0, due - whtPln));
  return { base, due, wht: whtPln, topUp };
}

function renderBrokerIncomeInfo(dividendOps, dividendTaxOps, interestOps, rates) {
  const all = [...dividendOps, ...dividendTaxOps, ...interestOps];
  if (all.length === 0) return '';

  const byYear = new Map();
  const add = (op, key) => {
    if (!op.iso) return;
    const year = op.iso.slice(0, 4);
    if (!byYear.has(year)) {
      byYear.set(year, {
        dividends: 0, dividendsPln: 0,
        tax: 0, taxPln: 0,
        interest: 0, interestPln: 0,
      });
    }
    const y = byYear.get(year);
    const rate = rateFor(rates, op.currency, op.iso).rate;
    y[key] += op.amount;
    y[key + 'Pln'] += op.amount * rate;
  };
  dividendOps.forEach(op => add(op, 'dividends'));
  dividendTaxOps.forEach(op => add(op, 'tax'));
  interestOps.forEach(op => add(op, 'interest'));

  let totalTopUp = 0;
  const rows = [...byYear.entries()]
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([year, y]) => {
      const t = dividendTopUp(y.dividendsPln, y.taxPln);
      totalTopUp += t.topUp;
      return `<tr>
        <td>${esc(year)}</td>
        <td class="num">${fmt(y.dividendsPln)}</td>
        <td class="num">${fmt(t.due)}</td>
        <td class="num">${fmt(y.taxPln)}</td>
        <td class="num"><strong>${fmt(t.topUp)}</strong></td>
        <td class="num">${fmt(y.interestPln)}</td>
      </tr>`;
    }).join('');

  return `
  <div class="xtb-info">
    <p>ℹ️ Przychody pasywne</p>
    <table class="summary-subtable">
      <thead>
        <tr>
          <th>Rok</th><th>Dywidendy brutto PLN</th><th>Podatek należny (19%) PLN</th>
          <th>Podatek u źródła PLN</th><th>Do dopłaty PLN</th><th>Odsetki PLN</th>
        </tr>
      </thead>
      <tbody>${rows}</tbody>
      <tfoot>
        <tr>
          <td><strong>Razem</strong></td>
          <td></td><td></td><td></td>
          <td class="num"><strong>${fmt(totalTopUp)} PLN</strong></td>
          <td></td>
        </tr>
      </tfoot>
    </table>
    <p class="note">Dywidendy opodatkowane są 19% zryczałtowanym podatkiem (art. 30a
      ust. 1 pkt 1 ustawy o PIT) i wykazywane w PIT-38 wraz z PIT/ZG. Podatek zapłacony
      za granicą odlicza się do wysokości podatku należnego, więc przy stawce niższej
      niż 19% (np. 15% w USA) powstaje dopłata pokazana powyżej. Kwoty zaokrąglone do
      pełnych groszy w górę (art. 63 § 1a Ordynacji podatkowej). Odsetki od wolnych
      środków rozlicza zwykle sam broker (informacyjnie).</p>
  </div>`;
}

function renderBrokerResults(report, rates) {
  const { positions, dividendOps, dividendTaxOps, interestOps } = report;
  const groups = xtbGroupBySaleDate(positions);

  const groupHtml = [...groups.entries()]
    .map(([taxIso, ps]) => renderBrokerSaleGroup(taxIso, ps, rates))
    .join('');

  const annualHtml = renderBrokerAnnualSummaries(
    brokerYearSummaries(positions, rates));

  const incomeHtml = renderBrokerIncomeInfo(
    dividendOps ?? [], dividendTaxOps ?? [], interestOps ?? [], rates);

  document.getElementById('results').innerHTML =
    groupHtml + annualHtml + incomeHtml;

  bindTaxInputs();

  return groups;
}

/** Full processing flow for one of the multi-broker reports. */
async function processBrokerFile(file, report, brokerLabel) {
  applySettlementMode(brokerLabel);
  const { positions, dividendOps, dividendTaxOps, interestOps } = report;

  if (!positions || positions.length === 0) {
    showError(
      `Nie znaleziono zamkniętych transakcji w pliku. ` +
      `Upewnij się, że wczytałeś raport z ${brokerLabel}.`,
    );
    return;
  }

  // Collect all (tax date, currency) pairs that need NBP rates.
  const rateEntries = [];
  for (const p of positions) {
    rateEntries.push({ iso: saleTaxIso(p), currency: p.currency });
    rateEntries.push({ iso: costTaxIso(p), currency: p.currency });
  }
  for (const op of [...(dividendOps ?? []), ...(dividendTaxOps ?? []), ...(interestOps ?? [])]) {
    if (op.iso) rateEntries.push({ iso: op.iso, currency: op.currency });
  }
  const needRates = rateEntries.filter(e => e.currency !== 'PLN');

  let nbpRates = new Map();
  if (needRates.length) {
    const uniqueCount = new Set(
      needRates.map(e => `${e.currency}|${e.iso}`)).size;
    document.getElementById('loadingText').textContent =
      `Pobieranie kursów NBP (${uniqueCount} ${uniqueCount === 1 ? 'data' : 'daty/dat'})…`;

    const nbpLog = document.getElementById('nbpLog');
    try {
      nbpRates = await fetchNbpRatesMulti(
        needRates,
        (iso, cur, { rate, effectiveDate }) => {
          const div = document.createElement('div');
          div.className = 'nbp-log-entry';
          div.textContent =
            `Kurs NBP ${cur}/PLN na ${effectiveDate}: ${fmt(rate, 4)}` +
            ` (rozliczenie ${formatDate(iso)})`;
          nbpLog.appendChild(div);
        },
      );
    } catch (err) {
      showError(`Błąd NBP API: ${err.message}`);
      return;
    }
  }

  let groups;
  try {
    groups = renderBrokerResults(report, nbpRates);
  } catch (err) {
    showError(`Błąd podczas obliczania: ${err.message}`);
    return;
  }

  document.getElementById('resultsFilename').textContent =
    `${file.name} · ${brokerLabel} · ${positions.length} pozycji · ${groups.size} dni sprzedaży`;

  document.getElementById('loadingSection').classList.add('hidden');
  document.getElementById('resultsSection').classList.remove('hidden');
}

// ─────────────────────────────────────────────────────────────
// App state & event handling
// ─────────────────────────────────────────────────────────────

// Ostatnio wczytany plik — pozwala przeliczyć wyniki po zmianie
// ustawienia dnia rozliczenia bez ponownego wskazywania pliku.
let lastFile = null;

/**
 * Apply the settlement mode chosen in the UI. 'auto' picks T+1 for
 * E*TRADE (US stock plans) and T+2 for the remaining brokers; explicit
 * settlement dates from a report (IBKR) still win per transaction.
 */
function applySettlementMode(reportKind) {
  const select = typeof document !== 'undefined'
    ? document.getElementById('settlementMode')
    : null;
  const selected = select && select.value ? select.value : 'auto';
  const mode = selected === 'auto'
    ? (reportKind === 'E*TRADE' ? 'T1' : 'T2')
    : selected;
  setSettlementMode(mode);
}

function resetApp() {
  lastFile = null;
  document.getElementById('uploadSection').classList.remove('hidden');
  document.getElementById('loadingSection').classList.add('hidden');
  document.getElementById('errorSection').classList.add('hidden');
  document.getElementById('resultsSection').classList.add('hidden');
  document.getElementById('fileInput').value = '';
  document.getElementById('results').innerHTML = '';
  document.getElementById('nbpLog').innerHTML = '';
}

function showError(msg) {
  document.getElementById('loadingSection').classList.add('hidden');
  document.getElementById('errorSection').classList.remove('hidden');
  document.getElementById('errorBox').textContent = msg;
}

/** Full processing flow for an XTB account statement. */
async function processXtbFile(file, arrayBuffer) {
  applySettlementMode('XTB');
  let report;
  try {
    report = readXtbReport(arrayBuffer, file.name);
  } catch (err) {
    showError(`Błąd podczas parsowania pliku XTB: ${err.message}`);
    return;
  }

  const { currency, positions, interestOps, interestTaxOps } = report;

  if (positions.length === 0) {
    showError(
      'Nie znaleziono zamkniętych pozycji (arkusz "Closed Positions") w pliku. ' +
      'Upewnij się, że wczytałeś raport z XTB.',
    );
    return;
  }

  // Collect all tax dates (settlement) that need NBP rates
  const allIsoDates = [];
  for (const p of positions) {
    allIsoDates.push(saleTaxIso(p), costTaxIso(p));
  }
  for (const op of [...interestOps, ...interestTaxOps]) {
    if (op.iso) allIsoDates.push(op.iso);
  }

  let nbpRates = null;
  if (currency !== 'PLN') {
    const uniqueCount = new Set(allIsoDates).size;
    document.getElementById('loadingText').textContent =
      `Pobieranie kursów NBP (${uniqueCount} ${uniqueCount === 1 ? 'data' : 'daty/dat'})…`;

    const nbpLog = document.getElementById('nbpLog');
    try {
      nbpRates = await fetchNbpRates(
        allIsoDates,
        (iso, { rate, effectiveDate }) => {
          const div = document.createElement('div');
          div.className = 'nbp-log-entry';
          div.textContent =
            `Kurs NBP ${currency}/PLN na ${effectiveDate}: ${fmt(rate, 4)}` +
            ` (rozliczenie ${formatDate(iso)})`;
          nbpLog.appendChild(div);
        },
        currency,
      );
    } catch (err) {
      showError(`Błąd NBP API: ${err.message}`);
      return;
    }
  }

  let groups;
  try {
    groups = renderXtbResults(report, nbpRates);
  } catch (err) {
    showError(`Błąd podczas obliczania: ${err.message}`);
    return;
  }

  document.getElementById('resultsFilename').textContent =
    `${file.name} · XTB · ${positions.length} pozycji · ${groups.size} dni sprzedaży`;

  document.getElementById('loadingSection').classList.add('hidden');
  document.getElementById('resultsSection').classList.remove('hidden');
}

async function processFile(file) {
  if (!/\.(xlsx|xls|xlsm|csv)$/i.test(file.name)) {
    showError(
      'Wybierz plik w formacie .xlsx, .xls, .xlsm lub .csv ' +
      '(raport brokera: E*TRADE, XTB, IBKR, Trading 212, Revolut lub eToro).');
    return;
  }

  lastFile = file;

  document.getElementById('uploadSection').classList.add('hidden');
  document.getElementById('loadingSection').classList.remove('hidden');
  document.getElementById('loadingText').textContent = 'Wczytywanie pliku…';
  document.getElementById('nbpLog').innerHTML = '';

  let arrayBuffer;
  try {
    arrayBuffer = await file.arrayBuffer();
  } catch (err) {
    showError(`Nie udało się wczytać pliku: ${err.message}`);
    return;
  }

  // Auto-detect the report type (eToro, IBKR, Trading 212, Revolut,
  // XTB or E*TRADE Gains & Losses).
  let probe;
  try {
    probe = XLSX.read(new Uint8Array(arrayBuffer), {
      type: 'array',
      cellDates: false,
    });
  } catch (err) {
    showError(`Błąd podczas parsowania pliku: ${err.message}`);
    return;
  }

  const probeRows = () => XLSX.utils.sheet_to_json(
    probe.Sheets[probe.SheetNames[0]],
    { header: 1, raw: true, defval: null });

  try {
    if (isEtoroWorkbook(probe)) {
      await processBrokerFile(file, readEtoroReport(probe), 'eToro');
      return;
    }
    const rows = probeRows();
    if (isIbkrRows(rows)) {
      await processBrokerFile(file, readIbkrRows(rows), 'IBKR');
      return;
    }
    if (isT212Rows(rows)) {
      await processBrokerFile(file, readT212Rows(rows), 'Trading 212');
      return;
    }
    if (isRevolutRows(rows)) {
      await processBrokerFile(file, readRevolutRows(rows), 'Revolut');
      return;
    }
  } catch (err) {
    showError(`Błąd podczas parsowania pliku: ${err.message}`);
    return;
  }

  if (isXtbWorkbook(probe)) {
    await processXtbFile(file, arrayBuffer);
    return;
  }

  let transactions;
  try {
    transactions = readTransactions(arrayBuffer);
  } catch (err) {
    showError(`Błąd podczas parsowania pliku Excel/CSV: ${err.message}`);
    return;
  }

  if (transactions.length === 0) {
    showError(
      'Nie znaleziono transakcji sprzedaży (Record Type = "Sell") w pliku. ' +
      'Upewnij się, że wczytałeś plik Gains & Losses z E*TRADE.',
    );
    return;
  }

  // Collect all tax dates (settlement) that need NBP rates
  applySettlementMode('E*TRADE');
  const allIsoDates = [];
  for (const t of transactions) {
    const saleIso = parseDateToIso(t['Date Sold']);
    if (saleIso) allIsoDates.push(settlementDate(saleIso));

    if (
      t['Plan Type'] === 'ESPP' &&
      t['Purchase Date'] &&
      t['Purchase Date'] !== '--'
    ) {
      const purchaseIso = parseDateToIso(t['Purchase Date']);
      if (purchaseIso) allIsoDates.push(settlementDate(purchaseIso));
    }
  }

  const uniqueCount = new Set(allIsoDates).size;
  document.getElementById('loadingText').textContent =
    `Pobieranie kursów NBP (${uniqueCount} ${uniqueCount === 1 ? 'data' : 'daty/dat'})…`;

  const nbpLog = document.getElementById('nbpLog');
  let nbpRates;
  try {
    nbpRates = await fetchNbpRates(allIsoDates, (iso, { rate, effectiveDate }) => {
      const div = document.createElement('div');
      div.className = 'nbp-log-entry';
      div.textContent =
        `Kurs NBP USD/PLN na ${effectiveDate}: ${fmt(rate, 4)}` +
        ` (rozliczenie ${formatDate(iso)})`;
      nbpLog.appendChild(div);
    });
  } catch (err) {
    showError(`Błąd NBP API: ${err.message}`);
    return;
  }

  try {
    const groups = groupBySaleDate(transactions);
    document.getElementById('resultsFilename').textContent =
      `${file.name} · ${transactions.length} transakcji · ${groups.size} pakietów`;
    renderResults(transactions, nbpRates);
  } catch (err) {
    showError(`Błąd podczas obliczania: ${err.message}`);
    return;
  }

  document.getElementById('loadingSection').classList.add('hidden');
  document.getElementById('resultsSection').classList.remove('hidden');
}

document.addEventListener('DOMContentLoaded', () => {
  const fileInput  = document.getElementById('fileInput');
  const uploadZone = document.getElementById('uploadZone');

  fileInput.addEventListener('change', e => {
    const file = e.target.files[0];
    if (file) processFile(file);
  });

  uploadZone.addEventListener('dragover', e => {
    e.preventDefault();
    uploadZone.classList.add('drag-over');
  });

  uploadZone.addEventListener('dragleave', () => {
    uploadZone.classList.remove('drag-over');
  });

  uploadZone.addEventListener('drop', e => {
    e.preventDefault();
    uploadZone.classList.remove('drag-over');
    const file = e.dataTransfer.files[0];
    if (file) processFile(file);
  });

  // Allow clicking anywhere on the upload zone to trigger file picker.
  // The <label for="fileInput"> already opens the dialog natively,
  // so we must skip it (and the input itself) to avoid double-open.
  uploadZone.addEventListener('click', e => {
    if (e.target === fileInput || e.target.closest('label[for="fileInput"]')) return;
    fileInput.click();
  });

  // Zmiana dnia rozliczenia transakcji przelicza ostatnio wczytany plik.
  const settlementSelect = document.getElementById('settlementMode');
  if (settlementSelect) {
    settlementSelect.addEventListener('change', () => {
      if (!lastFile) return;
      document.getElementById('loadingSection').classList.remove('hidden');
      document.getElementById('errorSection').classList.add('hidden');
      document.getElementById('resultsSection').classList.add('hidden');
      processFile(lastFile);
    });
  }
});

// ─────────────────────────────────────────────────────────────
// Document popup (LICENSE / OPEN_SOURCE.md)
// ─────────────────────────────────────────────────────────────

/**
 * Render a Markdown subset (headings, emphasis, links, lists, code
 * blocks and inline code) to HTML. Used by the document popup so that
 * e.g. OPEN_SOURCE.md is displayed formatted, not as plain text.
 */
function renderMarkdown(md) {
  const inline = (s) => esc(s)
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
    .replace(/\*([^*]+)\*/g, '<em>$1</em>')
    .replace(/\[([^\]]+)\]\(([^)]+)\)/g, (m, text, href) => {
      if (/^(https?:|mailto:|#)/i.test(href)) {
        return `<a href="${href}" target="_blank" rel="noopener">${text}</a>`;
      }
      // Strony HTML (np. web/index.html) — zwykła nawigacja, nie dokument.
      // Aplikacja jest serwowana z treści katalogu web/, więc ścieżka
      // "web/..." jest skraciana (lokalnie i na GitHub Pages).
      if (/\.html?(#.*)?$/i.test(href)) {
        return `<a href="${esc(href.replace(/^web\//, ''))}" target="_blank" rel="noopener">${text}</a>`;
      }
      // Link wewnętrzny (np. LICENSE w OPEN_SOURCE.md) — otwórz w popupie.
      return `<a href="#" data-doc="${esc(href)}">${text}</a>`;
    });

  const lines = String(md).replace(/\r\n/g, '\n').split('\n');
  let html = '';
  let para = [];   // bufor akapitu
  let list = null; // 'ul' | 'ol'
  let code = null; // bufor bloku kodu (null = nie jesteśmy w bloku)

  const flushPara = () => {
    if (para.length) {
      html += `<p>${inline(para.join(' '))}</p>`;
      para = [];
    }
  };
  const closeList = () => {
    if (list) {
      html += `</${list}>`;
      list = null;
    }
  };
  const flushAll = () => { flushPara(); closeList(); };

  for (const line of lines) {
    if (code !== null) {
      if (/^```/.test(line)) {
        html += `<pre><code>${esc(code.join('\n'))}</code></pre>`;
        code = null;
      } else {
        code.push(line);
      }
      continue;
    }
    if (/^```/.test(line)) {
      flushAll();
      code = [];
      continue;
    }
    const heading = line.match(/^(#{1,6})\s+(.*)$/);
    if (heading) {
      flushAll();
      const level = Math.min(heading[1].length + 2, 6); // # → h3 w popupie
      html += `<h${level}>${inline(heading[2])}</h${level}>`;
      continue;
    }
    const ul = line.match(/^\s*[-*]\s+(.*)$/);
    const ol = line.match(/^\s*\d+[.)]\s+(.*)$/);
    if (ul || ol) {
      flushPara();
      const kind = ul ? 'ul' : 'ol';
      if (list !== kind) {
        closeList();
        html += `<${kind}>`;
        list = kind;
      }
      html += `<li>${inline((ul || ol)[1])}</li>`;
      continue;
    }
    if (!line.trim()) {
      flushAll();
      continue;
    }
    closeList();
    para.push(line.trim());
  }
  if (code !== null) {
    html += `<pre><code>${esc(code.join('\n'))}</code></pre>`;
  }
  flushAll();
  return html;
}

/**
 * Fetch a document's text. Tries the page's own directory first, then one
 * level up — locally the app is served from /web/ while LICENSE and
 * OPEN_SOURCE.md live in the repository root (on GitHub Pages both are
 * copied to the site root, so the first path works).
 */
async function fetchDocText(path) {
  for (const candidate of [path, '../' + path]) {
    try {
      const res = await fetch(candidate);
      if (res.ok) return { text: await res.text(), url: candidate };
    } catch (e) {
      // Sieć niedostępna — spróbuj kolejnej ścieżki.
    }
  }
  return null;
}

/** Open the document popup and render the given file inside it. */
async function openDocModal(path, title) {
  const modal = document.getElementById('docModal');
  const body = document.getElementById('docModalBody');
  document.getElementById('docModalTitle').textContent = title || path;
  body.innerHTML = '<p class="doc-modal-loading">Wczytywanie…</p>';
  modal.classList.remove('hidden');
  document.body.style.overflow = 'hidden';

  const doc = await fetchDocText(path);
  if (!doc) {
    body.innerHTML = `<p class="doc-modal-error">Nie udało się wczytać pliku ${esc(path)}.</p>`;
    return;
  }
  // Markdown — sformatuj; czysty tekst (LICENSE) — zachowaj układ tekstu.
  body.innerHTML = /\.md$/i.test(path)
    ? renderMarkdown(doc.text)
    : `<pre class="doc-plain">${esc(doc.text)}</pre>`;

  const download = document.getElementById('docModalDownload');
  download.href = doc.url;
  download.setAttribute('download', path.split('/').pop());
}

/** Close the document popup. */
function closeDocModal() {
  document.getElementById('docModal').classList.add('hidden');
  document.body.style.overflow = '';
}

document.addEventListener('DOMContentLoaded', () => {
  // Linki w stopce (i każde inne a[data-doc]) otwierają popup zamiast nawigować.
  document.querySelectorAll('a[data-doc]').forEach(link => {
    link.addEventListener('click', e => {
      e.preventDefault();
      openDocModal(link.dataset.doc, link.dataset.docTitle || link.textContent.trim());
    });
  });

  document.getElementById('docModalClose').addEventListener('click', closeDocModal);
  document.getElementById('docModalBackdrop').addEventListener('click', closeDocModal);
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') closeDocModal();
  });

  // Linki wewnątrz popupu: dokumenty (data-doc) otwierają popup,
  // link do samej aplikacji (index.html) po prostu go zamyka.
  document.getElementById('docModalBody').addEventListener('click', e => {
    const link = e.target.closest('a');
    if (!link) return;
    if (link.dataset.doc) {
      e.preventDefault();
      openDocModal(link.dataset.doc, link.textContent.trim());
      return;
    }
    const href = link.getAttribute('href') || '';
    if (/index\.html$/.test(href)) {
      e.preventDefault();
      closeDocModal();
    }
  });
});
