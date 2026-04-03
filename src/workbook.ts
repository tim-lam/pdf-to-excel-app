import path from 'node:path';
import { PDFParse } from 'pdf-parse';
import XLSX from 'xlsx';

type SummaryRow = {
  fileName: string;
  pageCount: number;
  textRowCount: number;
  tableCount: number;
  status: string;
};

type TextRow = {
  page: number;
  line: number;
  text: string;
};

type UploadedPdf = {
  originalname: string;
  buffer: Buffer;
};

export async function buildWorkbookFromPdfs(files: UploadedPdf[]): Promise<Buffer> {
  const workbook = XLSX.utils.book_new();
  const summaryRows: SummaryRow[] = [];

  for (const [index, file] of files.entries()) {
    const baseName = path.parse(file.originalname).name || `pdf-${index + 1}`;
    let parser: PDFParse | undefined;

    try {
      parser = new PDFParse({ data: new Uint8Array(file.buffer) });
      const info = await parser.getInfo();
      const textResult = await parser.getText();
      const tableResult = await parser.getTable();

      const textRows = flattenTextRows(textResult.pages);
      const textSheetName = createSheetName(baseName, workbook.SheetNames, 'Text');
      const textSheetData = textRows.length
        ? textRows
        : [{ page: 0, line: 0, text: 'No extractable text found.' }];

      XLSX.utils.book_append_sheet(
        workbook,
        XLSX.utils.json_to_sheet(textSheetData),
        textSheetName,
      );

      let tableCount = 0;
      for (const page of tableResult.pages) {
        for (const table of page.tables) {
          tableCount += 1;
          const tableSheetName = createSheetName(baseName, workbook.SheetNames, `T${tableCount}`);
          const tableRows = table.map((row, rowIndex) => {
            const record: Record<string, string | number> = { page: page.num, row: rowIndex + 1 };

            row.forEach((cell, cellIndex) => {
              record[`column_${cellIndex + 1}`] = cell;
            });

            return record;
          });

          XLSX.utils.book_append_sheet(
            workbook,
            XLSX.utils.json_to_sheet(tableRows.length ? tableRows : [{ page: page.num, row: 1 }]),
            tableSheetName,
          );
        }
      }

      summaryRows.push({
        fileName: file.originalname,
        pageCount: info.total,
        textRowCount: textRows.length,
        tableCount,
        status: 'processed',
      });
    } catch (error) {
      summaryRows.push({
        fileName: file.originalname,
        pageCount: 0,
        textRowCount: 0,
        tableCount: 0,
        status: formatError(error),
      });
    } finally {
      if (parser) {
        await parser.destroy().catch(() => undefined);
      }
    }
  }

  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(summaryRows),
    createSheetName('Summary', workbook.SheetNames),
  );

  return XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
}

function flattenTextRows(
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
        page: page.num,
        line: lineIndex + 1,
        text: line,
      })),
  );
}

function createSheetName(baseName: string, existingNames: string[], suffix?: string): string {
  const normalizedBase = baseName.replace(/[\\/*?:[\]]/g, ' ').trim() || 'Sheet';
  const joined = suffix ? `${normalizedBase} ${suffix}` : normalizedBase;
  const seed = joined.slice(0, 31) || 'Sheet';

  if (!existingNames.includes(seed)) {
    return seed;
  }

  let counter = 2;
  while (counter < 1000) {
    const candidate = `${seed.slice(0, 31 - String(counter).length - 1)} ${counter}`;
    if (!existingNames.includes(candidate)) {
      return candidate;
    }
    counter += 1;
  }

  return `Sheet ${Date.now()}`.slice(0, 31);
}

function formatError(error: unknown): string {
  if (error instanceof Error) {
    return error.message;
  }

  return 'Unknown error';
}
