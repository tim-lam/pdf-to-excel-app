import { PDFParse } from 'pdf-parse';
import XLSX from 'xlsx';

type UploadedPdf = {
  originalname: string;
  buffer: Buffer;
};

type ExistingWorkbookData = {
  summaryRows: SummaryRow[];
  statementRows: StatementRow[];
  transactionRows: TransactionRow[];
  rawTextRows: TextRow[];
};

type SummaryRow = {
  source_file: string;
  account_number: string;
  statement_period: string;
  statement_end: string;
  asset_class: string;
  market_value: number | null;
  percent_of_account: number | null;
  visual_bar: string;
};

type StatementRow = {
  source_file: string;
  account_number: string;
  statement_period: string;
  statement_start: string;
  statement_end: string;
  page_count: number;
  transaction_count: number;
  status: string;
};

type TransactionRow = {
  source_file: string;
  account_number: string;
  statement_period: string;
  statement_start: string;
  statement_end: string;
  page: number;
  section: string;
  subsection: string;
  transaction_date: string;
  process_date: string;
  activity: string;
  description: string;
  security_name: string;
  symbol: string;
  quantity: number | null;
  unit_price: number | null;
  charges_interest: number | null;
  amount: number | null;
  location: string;
};

type SecuritySummaryRow = {
  symbol: string;
  security_name: string;
  transaction_count: number;
  total_quantity: number;
  positive_amount: number;
  negative_amount: number;
  net_amount: number;
  total_charges_interest: number;
  first_statement_end: string;
  last_statement_end: string;
};

type TextRow = {
  source_file: string;
  page: number;
  line: number;
  text: string;
};

type StatementMeta = {
  accountNumber: string;
  statementPeriod: string;
  statementStart: string;
  statementEnd: string;
};

const TRANSACTION_HEADERS: Array<keyof TransactionRow> = [
  'source_file',
  'account_number',
  'statement_period',
  'statement_start',
  'statement_end',
  'page',
  'section',
  'subsection',
  'transaction_date',
  'process_date',
  'activity',
  'description',
  'security_name',
  'symbol',
  'quantity',
  'unit_price',
  'charges_interest',
  'amount',
  'location',
];

const SECURITY_SUMMARY_HEADERS: Array<keyof SecuritySummaryRow> = [
  'symbol',
  'security_name',
  'transaction_count',
  'total_quantity',
  'positive_amount',
  'negative_amount',
  'net_amount',
  'total_charges_interest',
  'first_statement_end',
  'last_statement_end',
];

const SUMMARY_HEADERS: Array<keyof SummaryRow> = [
  'source_file',
  'account_number',
  'statement_period',
  'statement_end',
  'asset_class',
  'market_value',
  'percent_of_account',
  'visual_bar',
];

const STATEMENT_HEADERS: Array<keyof StatementRow> = [
  'source_file',
  'account_number',
  'statement_period',
  'statement_start',
  'statement_end',
  'page_count',
  'transaction_count',
  'status',
];

const RAW_TEXT_HEADERS: Array<keyof TextRow> = ['source_file', 'page', 'line', 'text'];

const KNOWN_ACTIVITY_PREFIXES = [
  'MoneyLink Txn Tfr',
  'Qual Div Reinvest',
  'Reinvested Shares',
  'Credit Interest',
];

const MODERN_TRANSACTION_PREFIXES = [
  'Purchase Reinvested Shares',
  'Dividend Qual. Dividend',
  'Dividend LT Cap Gain Rein',
  'Dividend Sttm Cap Gn Rein',
  'Interest Credit Interest',
];

export async function buildWorkbookFromPdfs(
  files: UploadedPdf[],
  existingWorkbookBuffer?: Buffer,
): Promise<Buffer> {
  const workbook = XLSX.utils.book_new();
  const existingData = existingWorkbookBuffer
    ? readExistingWorkbook(existingWorkbookBuffer)
    : emptyExistingWorkbookData();
  const summaryRows: SummaryRow[] = [...existingData.summaryRows];
  const statementRows: StatementRow[] = [...existingData.statementRows];
  const transactionRows: TransactionRow[] = [...existingData.transactionRows];
  const rawTextRows: TextRow[] = [...existingData.rawTextRows];

  for (const file of files) {
    let parser: PDFParse | undefined;

    try {
      parser = new PDFParse({ data: file.buffer });
      const info = await parser.getInfo();
      const textResult = await parser.getText();
      const pages = textResult.pages.map((page) => ({
        num: page.num,
        lines: page.text.split(/\r?\n/).map((line) => line.trim()).filter(Boolean),
      }));

      const meta = extractStatementMeta(pages);
      const parsedSummaryRows = extractSummaryRows(pages, file.originalname, meta);
      const parsedTransactions = extractTransactions(pages, file.originalname, meta);

      summaryRows.push(...parsedSummaryRows);
      transactionRows.push(...parsedTransactions);
      rawTextRows.push(...flattenTextRows(file.originalname, textResult.pages));

      statementRows.push({
        source_file: file.originalname,
        account_number: meta.accountNumber,
        statement_period: meta.statementPeriod,
        statement_start: meta.statementStart,
        statement_end: meta.statementEnd,
        page_count: info.total,
        transaction_count: parsedTransactions.length,
        status: 'processed',
      });
    } catch (error) {
      statementRows.push({
        source_file: file.originalname,
        account_number: '',
        statement_period: '',
        statement_start: '',
        statement_end: '',
        page_count: 0,
        transaction_count: 0,
        status: formatError(error),
      });
    } finally {
      if (parser) {
        await parser.destroy().catch(() => undefined);
      }
    }
  }

  const dedupedSummaryRows = dedupeSummaryRows(summaryRows);
  const dedupedTransactionRows = dedupeTransactionRows(transactionRows);
  const dedupedStatementRows = dedupeStatementRows(statementRows);
  const dedupedRawTextRows = dedupeRawTextRows(rawTextRows);
  const securitySummaryRows = buildSecuritySummaryRows(dedupedTransactionRows);

  appendSheet(
    workbook,
    'Summary',
    dedupedSummaryRows.length ? dedupedSummaryRows : [emptySummaryRow()],
    SUMMARY_HEADERS,
    [28, 14, 24, 14, 20, 14, 16, 28],
  );
  appendSheet(
    workbook,
    'Transactions',
    dedupedTransactionRows.length ? dedupedTransactionRows : [emptyTransactionRow()],
    TRANSACTION_HEADERS,
    [24, 14, 24, 14, 14, 8, 24, 20, 14, 14, 22, 36, 28, 12, 12, 12, 14, 14, 28],
  );
  appendSheet(
    workbook,
    'Security Summary',
    securitySummaryRows.length ? securitySummaryRows : [emptySecuritySummaryRow()],
    SECURITY_SUMMARY_HEADERS,
    [12, 28, 16, 14, 14, 14, 14, 20, 14, 14],
  );
  appendSheet(
    workbook,
    'Statements',
    dedupedStatementRows.length ? dedupedStatementRows : [emptyStatementRow()],
    STATEMENT_HEADERS,
    [28, 14, 24, 14, 14, 12, 16, 20],
  );
  appendSheet(
    workbook,
    'Raw Text',
    dedupedRawTextRows.length ? dedupedRawTextRows : [emptyRawTextRow()],
    RAW_TEXT_HEADERS,
    [28, 8, 8, 120],
  );

  return XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
}

function extractStatementMeta(
  pages: Array<{
    num: number;
    lines: string[];
  }>,
): StatementMeta {
  const allLines = pages.flatMap((page) => page.lines);
  const accountNumber = allLines.find((line) => /^\d{4}-\d{4}$/.test(line)) ?? '';
  const statementPeriod = extractStatementPeriod(allLines);
  const { start, end } = normalizeStatementPeriod(statementPeriod);

  return {
    accountNumber,
    statementPeriod,
    statementStart: start,
    statementEnd: end,
  };
}

function extractStatementPeriod(lines: string[]): string {
  const index = lines.findIndex((line) => line === 'Statement Period');
  if (index === -1) {
    return '';
  }

  const values: string[] = [];
  for (let cursor = index + 1; cursor < Math.min(index + 4, lines.length); cursor += 1) {
    const line = lines[cursor];
    if (
      !line ||
      line === 'Page 1 of 6' ||
      line === 'Page 1 of 8' ||
      line === 'Account Number' ||
      /^\d{4}-\d{4}$/.test(line) ||
      line.includes('Protect your privacy') ||
      line.includes('CHEUNG LAM')
    ) {
      break;
    }
    values.push(line);
    if (line.includes(',') || line.match(/\d{4}$/)) {
      const joined = values.join(' ').trim();
      if (joined.includes(' to ') || joined.match(/[A-Za-z]+ \d{1,2}-\d{1,2}, \d{4}$/)) {
        break;
      }
    }
  }

  return values.join(' ').replace(/\s+/g, ' ').trim();
}

function normalizeStatementPeriod(period: string): { start: string; end: string } {
  if (!period) {
    return { start: '', end: '' };
  }

  if (period.includes(' to ')) {
    const [start, end] = period.split(/\s+to\s+/);
    return { start: normalizeDateString(start), end: normalizeDateString(end) };
  }

  const rangeMatch = period.match(/^([A-Za-z]+) (\d{1,2})-(\d{1,2}), (\d{4})$/);
  if (rangeMatch) {
    const [, month, startDay, endDay, year] = rangeMatch;
    return {
      start: normalizeDateString(`${month} ${startDay}, ${year}`),
      end: normalizeDateString(`${month} ${endDay}, ${year}`),
    };
  }

  return { start: normalizeDateString(period), end: normalizeDateString(period) };
}

function normalizeDateString(value: string): string {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return value;
  }
  return date.toISOString().slice(0, 10);
}

function extractTransactions(
  pages: Array<{
    num: number;
    lines: string[];
  }>,
  sourceFile: string,
  meta: StatementMeta,
): TransactionRow[] {
  const rows: TransactionRow[] = [];
  let currentSection = '';
  let currentSubsection = '';
  let currentModernDate = '';

  for (const page of pages) {
    for (const line of page.lines) {
      if (line === 'Transaction Details') {
        currentSection = 'Transaction Details';
        currentSubsection = '';
        currentModernDate = '';
        continue;
      }

      if (line.startsWith('Transaction Detail - ')) {
        currentSection = line.replace('Transaction Detail - ', '').trim();
        currentSubsection = '';
        currentModernDate = '';
        continue;
      }

      if (!currentSection) {
        continue;
      }

      if (currentSection === 'Transaction Details') {
        if (
          isModernTransactionHeaderLine(line) ||
          line.startsWith('Total Transactions') ||
          line.startsWith('Date column represents') ||
          /^\d{2}\/\d{2}\s+through\s+\d{2}\/\d{2}:/.test(line)
        ) {
          continue;
        }

        if (startsWithModernDate(line)) {
          currentModernDate = line.slice(0, 5);
          const parsed = parseModernTransactionLine(
            line.slice(5).trim(),
            currentModernDate,
            sourceFile,
            meta,
            page.num,
          );
          if (parsed) {
            rows.push(parsed);
          }
          continue;
        }

        if (currentModernDate && startsWithModernTransactionPrefix(line)) {
          const parsed = parseModernTransactionLine(
            line,
            currentModernDate,
            sourceFile,
            meta,
            page.num,
          );
          if (parsed) {
            rows.push(parsed);
          }
        }
        continue;
      }

      if (line === '...' || line.startsWith('Total ') || line.startsWith('Endnotes For Your Account')) {
        continue;
      }

      if (isTransactionSubsection(line)) {
        currentSubsection = line;
        continue;
      }

      if (!startsWithDatePair(line)) {
        continue;
      }

      const parsed = parseTransactionLine(line, currentSection, currentSubsection);
      if (!parsed) {
        continue;
      }

      rows.push({
        source_file: sourceFile,
        account_number: meta.accountNumber,
        statement_period: meta.statementPeriod,
        statement_start: meta.statementStart,
        statement_end: meta.statementEnd,
        page: page.num,
        section: currentSection,
        subsection: currentSubsection,
        transaction_date: parsed.transactionDate,
        process_date: parsed.processDate,
        activity: parsed.activity,
        description: parsed.description,
        security_name: parsed.securityName,
        symbol: parsed.symbol,
        quantity: parsed.quantity,
        unit_price: parsed.unitPrice,
        charges_interest: parsed.chargesInterest,
        amount: parsed.amount,
        location: parsed.location,
      });
    }
  }

  return rows;
}

function extractSummaryRows(
  pages: Array<{
    num: number;
    lines: string[];
  }>,
  sourceFile: string,
  meta: StatementMeta,
): SummaryRow[] {
  const pageThree = pages.find((page) => page.num === 3);
  if (!pageThree) {
    return [];
  }

  const rows: SummaryRow[] = [];
  const allLines = pageThree.lines;

  for (const line of allLines) {
    if (line.startsWith('Total Cash and Cash Investments ')) {
      const numbers = extractNumberTokens(line);
      if (numbers.length >= 3) {
        rows.push(createSummaryRow(sourceFile, meta, 'Cash', numbers[1], numbers[numbers.length - 1]));
      }
      continue;
    }

    const match = line.match(/^(Cash|Equities|Equity Funds|Mutual Funds)\s+\$?\s*([\d,]+(?:\.\d+)?)\s+(\d+)%$/);
    if (match) {
      rows.push(createSummaryRow(sourceFile, meta, match[1], match[2], match[3]));
      continue;
    }

    const totalEquitiesMatch = line.match(/^Total Equities\s+\$([\d,]+(?:\.\d+)?)\s+\$([\d,]+(?:\.\d+)?)\s+\$([\d,]+(?:\.\d+)?)\s+\$([\d,]+(?:\.\d+)?)\s+(\d+)%$/);
    if (totalEquitiesMatch) {
      rows.push(createSummaryRow(sourceFile, meta, 'Equities', totalEquitiesMatch[1], totalEquitiesMatch[5]));
      continue;
    }

    const totalMutualFundsMatch = line.match(/^Total Mutual Funds\s+\$([\d,]+(?:\.\d+)?)\s+\$([\d,]+(?:\.\d+)?)\s+\$([\d,]+(?:\.\d+)?)\s+(\d+)%$/);
    if (totalMutualFundsMatch) {
      rows.push(createSummaryRow(sourceFile, meta, 'Mutual Funds', totalMutualFundsMatch[1], totalMutualFundsMatch[4]));
    }
  }

  return rows;
}

function extractNumberTokens(line: string): string[] {
  return Array.from(line.matchAll(/[\d,]+(?:\.\d+)?%?/g)).map((match) => match[0].replace(/%$/, ''));
}

function isModernTransactionHeaderLine(line: string): boolean {
  return (
    line === 'Date Category Action' ||
    line === 'Symbol/' ||
    line === 'CUSIP Description Quantity' ||
    line === 'Price/Rate' ||
    line === 'per Share($)' ||
    line === 'Charges/' ||
    line === 'Interest($) Amount($)' ||
    line === 'Realized' ||
    line === 'Gain/(Loss)($)'
  );
}

function startsWithModernDate(line: string): boolean {
  return /^\d{2}\/\d{2}\s+/.test(line);
}

function startsWithModernTransactionPrefix(line: string): boolean {
  return MODERN_TRANSACTION_PREFIXES.some((prefix) => line.startsWith(prefix));
}

function isTransactionSubsection(line: string): boolean {
  return (
    line.endsWith('Activity') ||
    line.endsWith('Activity Detail') ||
    line === 'Equities Activity'
  );
}

function startsWithDatePair(line: string): boolean {
  return /^\d{2}\/\d{2}\/\d{2}\s+\d{2}\/\d{2}\/\d{2}\s+/.test(line);
}

function parseTransactionLine(
  line: string,
  section: string,
  subsection: string,
): {
  transactionDate: string;
  processDate: string;
  activity: string;
  description: string;
  securityName: string;
  symbol: string;
  quantity: number | null;
  unitPrice: number | null;
  chargesInterest: number | null;
  amount: number | null;
  location: string;
} | null {
  const match = line.match(/^(\d{2}\/\d{2}\/\d{2})\s+(\d{2}\/\d{2}\/\d{2})\s+(.+)$/);
  if (!match) {
    return null;
  }

  const [, transactionDate, processDate, remainder] = match;
  const numericTokens = remainder.match(/(?:\(?-?[\d,]+(?:\.\d+)?\)?)(?:\s+(?:\(?-?[\d,]+(?:\.\d+)?\)?)){0,3}$/);

  if (section.includes('Purchases & Sales') || subsection === 'Equities Activity') {
    const purchaseMatch = remainder.match(
      /^(.*)\s+(\(?-?[\d,]+(?:\.\d+)?\)?)\s+(\(?-?[\d,]+(?:\.\d+)?\)?)\s+(\(?-?[\d,]+(?:\.\d+)?\)?)\s+(\(?-?[\d,]+(?:\.\d+)?\)?)$/,
    );
    if (!purchaseMatch) {
      return null;
    }

    const [, body, quantity, unitPrice, chargesInterest, amount] = purchaseMatch;
    const split = splitActivityAndDescription(body);
    const security = extractSecurity(split.description);

    return {
      transactionDate,
      processDate,
      activity: split.activity,
      description: split.description,
      securityName: security.securityName,
      symbol: security.symbol,
      quantity: parseMoneyLikeNumber(quantity),
      unitPrice: parseMoneyLikeNumber(unitPrice),
      chargesInterest: parseMoneyLikeNumber(chargesInterest),
      amount: parseMoneyLikeNumber(amount),
      location: '',
    };
  }

  if (!numericTokens) {
    return null;
  }

  const amountToken = numericTokens[0].trim().split(/\s+/).pop() ?? '';
  const body = remainder.slice(0, remainder.length - amountToken.length).trim();
  const split = splitActivityAndDescription(body);
  const security = extractSecurity(split.description);

  return {
    transactionDate,
    processDate,
    activity: split.activity,
    description: split.description,
    securityName: security.securityName,
    symbol: security.symbol,
    quantity: null,
    unitPrice: null,
    chargesInterest: null,
    amount: parseMoneyLikeNumber(amountToken),
    location: split.location,
  };
}

function parseModernTransactionLine(
  line: string,
  transactionDate: string,
  sourceFile: string,
  meta: StatementMeta,
  page: number,
): TransactionRow | null {
  const prefix = MODERN_TRANSACTION_PREFIXES.find((candidate) => line.startsWith(candidate));
  if (!prefix) {
    return null;
  }

  const remainder = line.slice(prefix.length).trim();

  if (prefix === 'Purchase Reinvested Shares') {
    const match = remainder.match(
      /^([A-Z0-9.]+)\s+(.+?)\s+(\(?-?[\d,]+(?:\.\d+)?\)?)\s+(\(?-?[\d,]+(?:\.\d+)?\)?)\s+(\(?-?[\d,]+(?:\.\d+)?\)?)$/,
    );
    if (!match) {
      return null;
    }

    const [, symbol, description, quantity, unitPrice, amount] = match;
    return {
      source_file: sourceFile,
      account_number: meta.accountNumber,
      statement_period: meta.statementPeriod,
      statement_start: meta.statementStart,
      statement_end: meta.statementEnd,
      page,
      section: 'Transaction Details',
      subsection: '',
      transaction_date: normalizeModernDate(transactionDate, meta.statementEnd),
      process_date: normalizeModernDate(transactionDate, meta.statementEnd),
      activity: prefix,
      description: `${symbol} ${description}`,
      security_name: description.trim(),
      symbol: symbol.trim(),
      quantity: parseMoneyLikeNumber(quantity),
      unit_price: parseMoneyLikeNumber(unitPrice),
      charges_interest: null,
      amount: parseMoneyLikeNumber(amount),
      location: '',
    };
  }

  const interestMatch = remainder.match(/^(.+?)\s+(\(?-?[\d,]+(?:\.\d+)?\)?)$/);
  if (!interestMatch) {
    return null;
  }

  const [, body, amount] = interestMatch;
  const symbolAndDescription = body.match(/^([A-Z0-9.]+)\s+(.+)$/);
  const symbol = symbolAndDescription ? symbolAndDescription[1].trim() : '';
  const description = symbolAndDescription ? symbolAndDescription[2].trim() : body.trim();

  return {
    source_file: sourceFile,
    account_number: meta.accountNumber,
    statement_period: meta.statementPeriod,
    statement_start: meta.statementStart,
    statement_end: meta.statementEnd,
    page,
    section: 'Transaction Details',
    subsection: '',
    transaction_date: normalizeModernDate(transactionDate, meta.statementEnd),
    process_date: normalizeModernDate(transactionDate, meta.statementEnd),
    activity: prefix,
    description: body.trim(),
    security_name: prefix === 'Interest Credit Interest' ? body.trim() : description,
    symbol,
    quantity: null,
    unit_price: null,
    charges_interest: null,
    amount: parseMoneyLikeNumber(amount),
    location: '',
  };
}

function normalizeModernDate(mmdd: string, statementEnd: string): string {
  const year = statementEnd.slice(0, 4);
  const [month, day] = mmdd.split('/');
  if (!year || !month || !day) {
    return mmdd;
  }
  return `${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`;
}

function splitActivityAndDescription(value: string): {
  activity: string;
  description: string;
  location: string;
} {
  const prefix = KNOWN_ACTIVITY_PREFIXES.find((candidate) => value.startsWith(candidate));
  if (prefix) {
    const description = value.slice(prefix.length).trim();
    return {
      activity: prefix,
      description,
      location: prefix === 'MoneyLink Txn Tfr' ? description : '',
    };
  }

  const tokens = value.split(/\s+/);
  const activity = tokens.slice(0, Math.min(3, tokens.length)).join(' ');
  const description = tokens.slice(Math.min(3, tokens.length)).join(' ');
  return { activity, description, location: '' };
}

function extractSecurity(description: string): { securityName: string; symbol: string } {
  const match = description.match(/^(.*?):\s*([A-Z.]+)$/);
  if (!match) {
    return { securityName: description, symbol: '' };
  }

  return {
    securityName: match[1].trim(),
    symbol: match[2].trim(),
  };
}

function flattenTextRows(
  sourceFile: string,
  pages: Array<{
    num: number;
    text: string;
  }>,
): TextRow[] {
  return pages.flatMap((page) =>
    page.text
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter(Boolean)
      .map((line, lineIndex) => ({
        source_file: sourceFile,
        page: page.num,
        line: lineIndex + 1,
        text: line,
      })),
  );
}

function buildSecuritySummaryRows(rows: TransactionRow[]): SecuritySummaryRow[] {
  const grouped = new Map<string, SecuritySummaryRow>();

  for (const row of rows) {
    const securityName = normalizeSecuritySummaryName(row);
    const key = [row.symbol, securityName].join('|');
    const existing = grouped.get(key);

    if (existing) {
      existing.transaction_count += 1;
      existing.total_quantity += row.quantity ?? 0;
      existing.positive_amount += (row.amount ?? 0) > 0 ? row.amount ?? 0 : 0;
      existing.negative_amount += (row.amount ?? 0) < 0 ? row.amount ?? 0 : 0;
      existing.net_amount += row.amount ?? 0;
      existing.total_charges_interest += row.charges_interest ?? 0;
      existing.first_statement_end = minDate(existing.first_statement_end, row.statement_end);
      existing.last_statement_end = maxDate(existing.last_statement_end, row.statement_end);
      continue;
    }

    grouped.set(key, {
      symbol: row.symbol,
      security_name: securityName,
      transaction_count: 1,
      total_quantity: row.quantity ?? 0,
      positive_amount: (row.amount ?? 0) > 0 ? row.amount ?? 0 : 0,
      negative_amount: (row.amount ?? 0) < 0 ? row.amount ?? 0 : 0,
      net_amount: row.amount ?? 0,
      total_charges_interest: row.charges_interest ?? 0,
      first_statement_end: row.statement_end,
      last_statement_end: row.statement_end,
    });
  }

  return Array.from(grouped.values()).sort((left, right) =>
    `${left.symbol}|${left.security_name}`.localeCompare(`${right.symbol}|${right.security_name}`),
  );
}

function parseMoneyLikeNumber(value: string): number | null {
  const normalized = value.replace(/[$,%]/g, '').replace(/,/g, '').trim();
  if (!normalized) {
    return null;
  }

  const negative = normalized.startsWith('(') && normalized.endsWith(')');
  const numeric = negative ? normalized.slice(1, -1) : normalized;
  const parsed = Number(numeric);

  if (Number.isNaN(parsed)) {
    return null;
  }

  return negative ? -parsed : parsed;
}

function appendSheet<T extends Record<string, string | number | null>>(
  workbook: XLSX.WorkBook,
  name: string,
  rows: T[],
  headers: Array<keyof T>,
  widths: number[],
): void {
  const sheet = XLSX.utils.json_to_sheet(rows, { header: headers as string[] });
  sheet['!cols'] = widths.map((wch) => ({ wch }));
  XLSX.utils.book_append_sheet(workbook, sheet, name);
}

function readExistingWorkbook(buffer: Buffer): ExistingWorkbookData {
  const workbook = XLSX.read(buffer, { type: 'buffer' });

  return {
    summaryRows: coerceRows<SummaryRow>(workbook, 'Summary', emptySummaryRow),
    statementRows: coerceRows<StatementRow>(workbook, 'Statements', emptyStatementRow),
    transactionRows: coerceRows<TransactionRow>(workbook, 'Transactions', emptyTransactionRow),
    rawTextRows: coerceRows<TextRow>(workbook, 'Raw Text', emptyRawTextRow),
  };
}

function coerceRows<T extends Record<string, string | number | null>>(
  workbook: XLSX.WorkBook,
  sheetName: string,
  emptyRowFactory: () => T,
): T[] {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) {
    return [];
  }

  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
    defval: null,
    raw: true,
  });

  const emptyKeys = Object.keys(emptyRowFactory());

  return rows
    .map((row) => {
      const normalized = emptyRowFactory();
      for (const key of emptyKeys) {
        normalized[key as keyof T] = (row[key] as T[keyof T]) ?? normalized[key as keyof T];
      }
      return normalized;
    })
    .filter((row) => !isCompletelyEmptyRow(row));
}

function isCompletelyEmptyRow<T extends Record<string, string | number | null>>(row: T): boolean {
  return Object.values(row).every((value) => value === '' || value === 0 || value === null);
}

function emptyExistingWorkbookData(): ExistingWorkbookData {
  return {
    summaryRows: [],
    statementRows: [],
    transactionRows: [],
    rawTextRows: [],
  };
}

function dedupeSummaryRows(rows: SummaryRow[]): SummaryRow[] {
  return dedupeByKey(
    rows,
    (row) =>
      [
        row.source_file,
        row.statement_end,
        normalizeString(row.asset_class),
        normalizeNumber(row.market_value),
        normalizeNumber(row.percent_of_account),
      ].join('|'),
  );
}

function dedupeTransactionRows(rows: TransactionRow[]): TransactionRow[] {
  return dedupeByKey(rows, buildTransactionKey);
}

function dedupeStatementRows(rows: StatementRow[]): StatementRow[] {
  return dedupeByKey(
    rows,
    (row) =>
      [
        row.source_file,
        row.account_number,
        row.statement_start,
        row.statement_end,
        row.page_count,
        row.transaction_count,
        row.status,
      ].join('|'),
  );
}

function dedupeRawTextRows(rows: TextRow[]): TextRow[] {
  return dedupeByKey(
    rows,
    (row) => [row.source_file, row.page, row.line, normalizeString(row.text)].join('|'),
  );
}

function dedupeByKey<T>(rows: T[], keyBuilder: (row: T) => string): T[] {
  const seen = new Set<string>();
  const deduped: T[] = [];

  for (const row of rows) {
    const key = keyBuilder(row);
    if (seen.has(key)) {
      continue;
    }
    seen.add(key);
    deduped.push(row);
  }

  return deduped;
}

function buildTransactionKey(row: TransactionRow): string {
  return [
    normalizeString(row.account_number),
    normalizeString(row.statement_end),
    normalizeString(row.section),
    normalizeString(row.subsection),
    normalizeString(row.transaction_date),
    normalizeString(row.process_date),
    normalizeString(row.activity),
    normalizeString(row.description),
    normalizeString(row.symbol),
    normalizeNumber(row.quantity),
    normalizeNumber(row.unit_price),
    normalizeNumber(row.charges_interest),
    normalizeNumber(row.amount),
  ].join('|');
}

function createSummaryRow(
  sourceFile: string,
  meta: StatementMeta,
  assetClass: string,
  marketValue: string,
  percentOfAccount: string,
): SummaryRow {
  const percent = Number(percentOfAccount);

  return {
    source_file: sourceFile,
    account_number: meta.accountNumber,
    statement_period: meta.statementPeriod,
    statement_end: meta.statementEnd,
    asset_class: assetClass,
    market_value: parseMoneyLikeNumber(marketValue),
    percent_of_account: Number.isNaN(percent) ? null : percent,
    visual_bar: Number.isNaN(percent) ? '' : '■'.repeat(Math.max(1, Math.round(percent / 4))),
  };
}

function normalizeString(value: string): string {
  return value.trim().replace(/\s+/g, ' ').toLowerCase();
}

function normalizeNumber(value: number | null): string {
  return value == null ? '' : value.toFixed(6);
}

function minDate(left: string, right: string): string {
  if (!left) {
    return right;
  }
  if (!right) {
    return left;
  }
  return left <= right ? left : right;
}

function maxDate(left: string, right: string): string {
  if (!left) {
    return right;
  }
  if (!right) {
    return left;
  }
  return left >= right ? left : right;
}

function emptyTransactionRow(): TransactionRow {
  return {
    source_file: '',
    account_number: '',
    statement_period: '',
    statement_start: '',
    statement_end: '',
    page: 0,
    section: '',
    subsection: '',
    transaction_date: '',
    process_date: '',
    activity: '',
    description: '',
    security_name: '',
    symbol: '',
    quantity: null,
    unit_price: null,
    charges_interest: null,
    amount: null,
    location: '',
  };
}

function emptySecuritySummaryRow(): SecuritySummaryRow {
  return {
    symbol: '',
    security_name: '',
    transaction_count: 0,
    total_quantity: 0,
    positive_amount: 0,
    negative_amount: 0,
    net_amount: 0,
    total_charges_interest: 0,
    first_statement_end: '',
    last_statement_end: '',
  };
}

function normalizeSecuritySummaryName(row: TransactionRow): string {
  const baseName = row.security_name || row.description;
  if (row.activity === 'Credit Interest') {
    return baseName.replace(/\s+\d{2}\/\d{2}-\d{2}\/\d{2}$/, '');
  }
  return baseName;
}

function emptyStatementRow(): StatementRow {
  return {
    source_file: '',
    account_number: '',
    statement_period: '',
    statement_start: '',
    statement_end: '',
    page_count: 0,
    transaction_count: 0,
    status: '',
  };
}

function emptySummaryRow(): SummaryRow {
  return {
    source_file: '',
    account_number: '',
    statement_period: '',
    statement_end: '',
    asset_class: '',
    market_value: null,
    percent_of_account: null,
    visual_bar: '',
  };
}

function emptyRawTextRow(): TextRow {
  return {
    source_file: '',
    page: 0,
    line: 0,
    text: '',
  };
}

function formatError(error: unknown): string {
  if (error instanceof Error) {
    return error.message;
  }

  return 'Unknown error';
}
