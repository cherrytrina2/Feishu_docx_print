export function valueToText(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string' || typeof value === 'number') return String(value);
  if (typeof value === 'boolean') return value ? '是' : '否';
  if (Array.isArray(value)) {
    return value.map(valueToText).filter(Boolean).map((part) => part.replace(/^[\r\n]+|[\r\n]+$/g, '')).filter(Boolean).join('\n');
  }
  if (typeof value === 'object') {
    const object = value as Record<string, unknown>;
    return valueToText(object.text ?? object.name ?? object.value ?? object.content ?? '');
  }
  return String(value);
}
