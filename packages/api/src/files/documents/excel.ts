import { read, utils, SSF } from 'xlsx';
import { readFile, stat } from 'node:fs/promises';
import { workbookToText, SPREADSHEET_LIMITS, SpreadsheetLimitError } from './workbook';
import { assertSafeZipSize } from './zipSafety';

/**
 * Reads a spreadsheet as CSV text on the calling thread, within `SPREADSHEET_LIMITS`. Only for a
 * process made for one file: the server calls `spreadsheetToText`, which starts such a process.
 */
export async function readSpreadsheet(filePath: string): Promise<string> {
  if ((await stat(filePath)).size > SPREADSHEET_LIMITS.inputBytes) {
    throw new SpreadsheetLimitError();
  }
  const data = await readFile(filePath);
  const workbook = await parseSpreadsheetBytes(data);
  return workbookToText(workbook, utils, SSF.format);
}

/** Only called inside a resource-limited parser process. */
export async function parseSpreadsheetBytes(data: Buffer): Promise<ReturnType<typeof read>> {
  if (data.length > SPREADSHEET_LIMITS.inputBytes) throw new SpreadsheetLimitError();
  let preserveDisplayText = false;
  if (data.length >= 4 && data[0] === 0x50 && data[1] === 0x4b) {
    await assertSafeZipSize(data, {
      name: 'spreadsheet',
      onEntry: (name) => {
        // Same format markers SheetJS uses to select the OpenDocument parser.
        const marker = name
          .replace(/^Root Entry[\\/]/, '')
          .replace(/\\/g, '/')
          .toLowerCase();
        if (marker === 'meta-inf/manifest.xml' || marker === 'objectdata.xml') {
          preserveDisplayText = true;
        }
      },
    });
  } else {
    preserveDisplayText = data.includes(
      Buffer.from(
        'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
        data[0] === 0xff && data[1] === 0xfe ? 'utf16le' : 'utf8',
      ),
    );
  }
  // ODS stores display text in XML. Excel formatting stays deferred and budgeted.
  return read(data, {
    type: 'buffer',
    cellText: preserveDisplayText,
    cellNF: true,
    cellHTML: false,
    dense: false,
  });
}
