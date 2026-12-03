import type { TemplateValidation } from '../core/templateInspector';
import { scanTemplateTags, validateTemplate } from '../core/templateInspector';

export interface TemplateAuditReport extends TemplateValidation {
  matchedCount: number;
}

export async function buildTemplateAudit(
  templateBuffer: ArrayBuffer,
  availableFields: string[],
  mappings: Record<string, string> = {},
  format: 'docx' | 'xlsx' = 'docx',
): Promise<TemplateAuditReport> {
  const tags = format === 'xlsx' ? await scanExcelTemplateTags(templateBuffer) : scanTemplateTags(templateBuffer);
  const validation = validateTemplate(tags, availableFields, mappings);
  return {
    ...validation,
    matchedCount: validation.tags.length - validation.missing.length,
  };
}

async function scanExcelTemplateTags(templateBuffer: ArrayBuffer) {
  const { default: ExcelJS } = await import('exceljs');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(templateBuffer);
  const tags = new Map<string, { name: string; kind: 'text'; raw: string }>();
  for (const worksheet of workbook.worksheets) {
    worksheet.eachRow((row) => row.eachCell((cell) => {
      const text = typeof cell.value === 'string'
        ? cell.value
        : cell.value && typeof cell.value === 'object' && 'richText' in cell.value && Array.isArray(cell.value.richText)
          ? cell.value.richText.map((run) => run.text).join('')
          : null;
      if (text === null) return;
      for (const match of text.matchAll(/\{([^{}]+)\}/g)) {
        const name = match[1].trim();
        if (name) tags.set(name, { name, kind: 'text', raw: match[0] });
      }
    }));
  }
  return [...tags.values()];
}
