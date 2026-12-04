import type { EngineRecord } from './types';

export interface EvaluationContext {
  records: EngineRecord[];
  fileRecords: EngineRecord[];
  instanceCount: number;
  inRegion: boolean;
  warnings: string[];
}

export function parsePlaceholder(source: string): { field: string; filters: string[] } | null {
  const body = source.match(/^\{([^{}]+)\}$/)?.[1];
  if (body === undefined) return null;
  const parts = body.split('|');
  return { field: parts[0].trim(), filters: parts.slice(1).map((part) => part.trim()) };
}

export function evaluatePlaceholder(source: string, context: EvaluationContext): string {
  const parsed = parsePlaceholder(source);
  if (!parsed) return source;
  const { field, filters } = parsed;
  let output = context.records[0]?.text[field] ?? '';
  for (const filter of filters) {
    if (filter === 'ifMulti') {
      if (context.inRegion && context.instanceCount <= 1) return '';
      continue;
    }
    if (filter === 'join' || filter.startsWith('join:')) {
      const options = parseJoinOptions(filter);
      if (!options) {
        context.warnings.push(`未知过滤器“${filter}”：${source}`);
        return source;
      }
      const prefixOn = options.prefix !== undefined && new Set(context.fileRecords
        .map((record) => normalize(record.text[options.prefix!] ?? '')).filter(Boolean)).size > 1;
      const values: string[] = [];
      for (const record of context.records) {
        const value = record.text[field] ?? '';
        const prefix = options.prefix ? record.text[options.prefix] ?? '' : '';
        const item = value ? (prefixOn && prefix ? `${prefix}-${value}` : value) : '';
        if (item && !values.includes(item)) values.push(item);
      }
      output = values.join(options.separator);
      continue;
    }
    context.warnings.push(`未知过滤器“${filter}”：${source}`);
    return source;
  }
  return output;
}

function parseJoinOptions(filter: string): { separator: string; prefix?: string } | null {
  if (filter === 'join') return { separator: '/' };
  const options = filter.slice('join:'.length).split(',');
  let separator = '/';
  let prefix: string | undefined;
  for (const option of options) {
    if (option.startsWith('sep=')) separator = option.slice(4);
    else if (option.startsWith('prefix=')) prefix = option.slice(7).trim();
    else return null;
  }
  return separator.includes(',') ? null : { separator, prefix };
}

export function normalize(value: string): string {
  return value.replace(/\r\n?/g, '\n').trim();
}
