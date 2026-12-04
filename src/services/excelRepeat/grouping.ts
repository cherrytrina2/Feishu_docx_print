import { normalize } from './placeholder';
import type { EngineRecord, RepeatRegion } from './types';

export interface RecordGroup { records: EngineRecord[] }

export function splitFiles(records: EngineRecord[], fields: string[] = []): EngineRecord[][] {
  if (!fields.length) return [records];
  const groups = new Map<string, EngineRecord[]>();
  for (const record of records) {
    const key = fields.map((field) => normalize(record.text[field] ?? '')).join('\u0001');
    const group = groups.get(key) ?? [];
    group.push(record);
    groups.set(key, group);
  }
  return [...groups.values()];
}

export function groupInstances(records: EngineRecord[], region: RepeatRegion): RecordGroup[] {
  if (!region.groupBy?.length) return records.map((record) => ({ records: [record] }));
  const groups = new Map<string, EngineRecord[]>();
  for (const record of records) {
    const key = region.groupBy.map((field) => normalize(record.text[field] ?? '')).join('\u0001');
    const group = groups.get(key) ?? [];
    group.push(record);
    groups.set(key, group);
  }
  return [...groups.values()].map((items) => ({ records: items }));
}

export function orderInstances<T extends RecordGroup>(items: T[], fields: string[]): T[] {
  if (!fields.length) return items;
  const groups = new Map<string, T[]>();
  for (const item of items) {
    const value = normalize(item.records[0]?.text[fields[0]] ?? '');
    const group = groups.get(value) ?? [];
    group.push(item);
    groups.set(value, group);
  }
  return [...groups.values()].flatMap((group) => orderInstances(group, fields.slice(1)));
}
