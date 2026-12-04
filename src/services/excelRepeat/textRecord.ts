import type { RecordRenderData, TemplateMeta } from '../../types';
import { applyDateOnly } from '../../core/dateOnly';
import { applyTemplateMapping } from '../../core/templateMapping';
import { valueToText } from '../../core/valueText';
import type { EngineRecord } from './types';

export function buildEngineRecord(record: RecordRenderData, meta: TemplateMeta): EngineRecord {
  const dated = applyDateOnly(record.data, record.fields, meta.dateOnly ?? false);
  const raw = applyTemplateMapping(dated, meta.fieldMappings ?? {});
  return { raw, text: Object.fromEntries(Object.entries(raw).map(([key, value]) => [key, valueToText(value)])) };
}
