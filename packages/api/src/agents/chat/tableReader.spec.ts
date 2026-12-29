import { utils, write } from 'xlsx';
import { Readable } from 'node:stream';
import { spreadsheetParsingSchema } from 'librechat-data-provider';
import type { IMongoFile } from '@librechat/data-schemas';
import type { StrategyFunctions } from '~/types';
import type { TurnCaller } from '../scope';
import { createChatTableReader, compactTurnTables } from './tableReader';
import { resolveTurnDeliveryRouting } from '../files/delivery';
import { assertAgentAttachmentLimits } from '../attachments';
import { config, user } from './__tests__/helpers/agents';

const route = resolveTurnDeliveryRouting({ agent: { provider: 'openAI' } });
const filename = 'sales.xlsx';
const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
function setup() {
  const req: TurnCaller = {
    user: { ...user, tenantId: 'tenant' },
    config: {
      ...config,
      spreadsheetParsing: spreadsheetParsingSchema.parse({ tabularReaderEndpoints: ['openAI'] }),
    },
  };
  const sheet = utils.aoa_to_sheet([
    ['Name', 'Units'],
    ['North', 10.49],
    ['North', 20.49],
    ['South', 30],
  ]);
  sheet.B2.z = '0';
  sheet.B3.z = '0';
  sheet.B5 = { t: 'n', f: 'SUM(B2:B4)' };
  sheet['!ref'] = 'A1:J130000';
  const workbook = utils.book_new();
  utils.book_append_sheet(workbook, sheet, 'Data');
  const bytes: Buffer = write(workbook, { bookType: 'xlsx', type: 'buffer', compression: true });
  const file = {
    file_id: 'test-id',
    filename,
    type,
    user: user.id,
    tenantId: 'tenant',
    context: 'message_attachment',
    source: 'local',
    filepath: '/uploads/user/sales.xlsx',
    llmDeliveryPath: 'text',
    bytes: bytes.length,
    text: 'name,units\nNorth,10\nNorth,20\nSouth,30',
  } as unknown as IMongoFile;
  const getFiles = jest.fn(async () => [file]);
  const stream = jest.fn(async () => Readable.from([bytes]));
  const host = {
    req,
    getFiles,
    getStrategyFunctions: () => ({ getDownloadStream: stream }) as unknown as StrategyFunctions,
  };
  const reader = createChatTableReader(host)!;
  reader.configure('primary', route);
  const load = async () => ({ loadedTools: [] });
  async function invoke(input: Record<string, unknown>) {
    const result = await reader.load('primary', [reader.definition.name], load);
    return JSON.parse(await result.loadedTools[0].invoke(input));
  }
  return { host, file, reader, invoke, getFiles, stream, load };
}
describe('chat table reader', () => {
  it('is opt-in, respects chosen routes and does not apply to unattended runs', () => {
    const { host, file, reader } = setup();
    expect(createChatTableReader({ ...host, req: { user, config } })).toBeUndefined();
    expect(createChatTableReader({ ...host, unattended: true })).toBeUndefined();
    expect(createChatTableReader(host)?.configure('primary', { ...route, endpoint: 'other' })).toBe(
      false,
    );
    for (const override of [
      { user: 'other' },
      { tenantId: 'other' },
      { context: 'agent_resource' },
      { llmDeliveryPath: 'none' },
      { metadata: { destinationChosen: true } },
      { textFormat: 'html' },
      { source: 'text' },
    ]) {
      const other = { ...file, ...override } as IMongoFile;
      expect(reader.compact(other)).toBe(other);
    }
    const explicit = createChatTableReader(host)!;
    explicit.configure('primary', {
      ...route,
      endpointConfig: { ...route.endpointConfig, defaultLLMDeliveryPath: { fallback: 'text' } },
    });
    expect(explicit.compact(file)).toBe(file);
  });
  it('keeps bytes and count, replacing only text and only admitting selected references', async () => {
    const { reader, file, invoke, load } = setup();
    const dense = { ...file, text: 'a'.repeat(1000001) } as IMongoFile;
    expect(() => assertAgentAttachmentLimits({ attachments: [dense] })).toThrow(/limit/);
    const compact = compactTurnTables([dense], reader);
    expect(compact[0].bytes).toBe(file.bytes);
    expect(dense.text).toHaveLength(1000001);
    expect(assertAgentAttachmentLimits({ attachments: compact }).attachmentCount).toBe(1);
    expect(await invoke({ op: 'list' })).toEqual([]);
    reader.admit(compact);
    expect(await invoke({ op: 'list' })).toEqual([{ file: expect.any(String), filename }]);
    expect((await reader.load('child', [reader.definition.name], load)).loadedTools).toHaveLength(
      0,
    );
  });
  it('loads the owner-scoped XLSX through the native worker and preserves numeric values', async () => {
    const { reader, file, invoke, getFiles, stream } = setup();
    reader.admit([reader.compact(file)]);
    const [item] = await invoke({ op: 'list' });
    const result = await invoke({
      op: 'aggregate',
      file: item.file,
      columns: ['B'],
      filters: [{ column: 'A', operator: 'eq', value: 'North' }],
    });
    expect(result).toMatchObject({
      range: 'A1:B5',
      matched: 2,
      metrics: [{ numeric: 2, sum: 30.98 }],
    });
    expect(getFiles).toHaveBeenCalledWith(
      { user: user.id, tenantId: 'tenant', file_id: { $in: [file.file_id] } },
      {},
      {},
    );
    expect(stream).toHaveBeenCalledTimes(1);
    const all = await invoke({ op: 'aggregate', file: item.file, columns: ['B'] });
    expect(all.metrics[0].uncached).toBe(1);
    const grouped = await invoke({
      op: 'aggregate',
      file: item.file,
      columns: ['B'],
      group: ['A'],
    });
    expect(grouped.groups[0]).toMatchObject({
      key: ['North'],
      metrics: [{ numeric: 2, sum: 30.98 }],
    });
    const page = await invoke({ op: 'rows', file: item.file, columns: ['B'], limit: 1 });
    expect(page.rows[0].cells).toEqual([{ stored: 10.49, display: '10' }]);
  });
  it('rejects stale handles, wrong owners, missing or replaced storage and withdrawn files', async () => {
    const { reader, file, invoke, getFiles, stream } = setup();
    reader.admit([reader.compact(file)]);
    const [item] = await invoke({ op: 'list' });
    const q = { op: 'describe', file: item.file };
    const other = setup();
    other.reader.admit([other.reader.compact(other.file)]);
    expect(await other.invoke(q)).toHaveProperty('error');
    expect(other.getFiles).not.toHaveBeenCalled();
    for (const update of [
      { tenantId: 'another' },
      { user: 'another' },
      { trashedAt: new Date() },
      { filepath: '/changed' },
    ]) {
      getFiles.mockResolvedValueOnce([{ ...file, ...update } as IMongoFile]);
      expect(await invoke(q)).toHaveProperty('error');
    }
    getFiles.mockResolvedValueOnce([]);
    expect(await invoke(q)).toHaveProperty('error');
    reader.admit([]);
    expect(await invoke(q)).toHaveProperty('error');
    expect(stream).not.toHaveBeenCalled();
  });
  it('queries localized CSV with no storage or network calls and compares by position', async () => {
    const { reader, file, invoke, stream, getFiles } = setup();
    const csv = {
      ...file,
      filename: 'a.csv',
      source: 'text',
      type: 'text/csv',
      text: 'key;value\nA;1.234,56\nB;2,44',
    } as IMongoFile;
    const second = {
      ...csv,
      file_id: 'another',
      text: 'key;value\nA;1.234,56\nB;1,44',
    } as IMongoFile;
    getFiles.mockResolvedValue([csv, second]);
    reader.admit([reader.compact(csv), reader.compact(second)]);
    const [a, b] = await invoke({ op: 'list' });
    expect(
      await invoke({ op: 'aggregate', file: a.file, columns: ['B'], locale: 'it' }),
    ).toMatchObject({ metrics: [{ numeric: 2, sum: 1237 }] });
    expect(await invoke({ op: 'compare', file: a.file, other: b.file })).toMatchObject({
      changedRows: 1,
      differentCellsPerColumn: { B: 1 },
    });
    expect(stream).not.toHaveBeenCalled();
  });
});
