import type { TableJob } from './tableQuery';
import { SpreadsheetLimitError } from './workbook';
import { executeTableQuery } from './tableQuery';
import { ZipBombError } from './zipSafety';
import { readSpreadsheet } from './excel';

export type SpreadsheetReply = { ok: true; text: string } | { ok: false; limited: boolean };

async function run(input: string | TableJob): Promise<void> {
  let reply: SpreadsheetReply;
  try {
    reply = {
      ok: true,
      text:
        typeof input === 'string' ? await readSpreadsheet(input) : await executeTableQuery(input),
    };
  } catch (error) {
    reply = {
      ok: false,
      limited: error instanceof SpreadsheetLimitError || error instanceof ZipBombError,
    };
  }
  process.send?.(reply, () => process.disconnect());
}

if (process.argv[2]) {
  void run(process.argv[2]);
} else {
  process.once('message', (job: TableJob) => void run(job));
}
