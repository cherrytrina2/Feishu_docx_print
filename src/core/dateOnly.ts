import { FieldType } from '@lark-base-open/js-sdk';

export const DATE_ONLY_FORMAT = 'YYYY/MM/DD';

export function applyDateOnly(
  data: Record<string, unknown>,
  fields: Array<{ name: string; type: FieldType }>,
  enabled: boolean,
): Record<string, unknown> {
  if (!enabled) return data;
  const dateTypes = new Set([FieldType.DateTime, FieldType.CreatedTime, FieldType.ModifiedTime]);
  const result = { ...data };
  for (const field of fields) {
    if (!dateTypes.has(field.type)) continue;
    const value = result[field.name];
    if (typeof value === 'string') {
      const date = value.match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (date) result[field.name] = DATE_ONLY_FORMAT
        .replace('YYYY', date[1]).replace('MM', date[2]).replace('DD', date[3]);
    }
  }
  return result;
}
