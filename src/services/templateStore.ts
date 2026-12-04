import { openDB, type DBSchema, type IDBPDatabase } from 'idb';
import {
  DEFAULT_FILE_NAME_PATTERN,
  type StoredTemplate,
  type TemplateMeta,
  type TemplateSettings,
} from '../types';
import { DOCKET_REPEAT_PRESET } from '../config/docketRepeat';

interface TemplateDB extends DBSchema {
  templates: {
    key: string;
    value: StoredTemplate;
    indexes: { 'by-name': string };
  };
}

const DB_NAME = 'invoice-plugin-db';
const DB_VERSION = 1;
const STORE = 'templates';
const REMOVED_BUILTIN_TEMPLATE_ID = 'builtin-freight-invoice';
const DOCKET_TEMPLATE_ID = 'builtin-docket-template';
const DOCKET_TEMPLATE_NAME = '制单信息示例';

let dbPromise: Promise<IDBPDatabase<TemplateDB>> | null = null;

function getDB(): Promise<IDBPDatabase<TemplateDB>> {
  if (!dbPromise) {
    dbPromise = openDB<TemplateDB>(DB_NAME, DB_VERSION, {
      upgrade(db) {
        if (!db.objectStoreNames.contains(STORE)) {
          const store = db.createObjectStore(STORE, { keyPath: 'id' });
          store.createIndex('by-name', 'name');
        }
      },
    });
  }
  return dbPromise;
}

export async function listTemplates(): Promise<TemplateMeta[]> {
  const db = await getDB();
  const allResult = await db.getAll(STORE);
  const all = Array.isArray(allResult) ? allResult : [];
  return all
    .map((t) => ({
      id: t.id,
      name: t.name,
      isBuiltin: t.isBuiltin,
      createdAt: t.createdAt,
      fieldMappings: t.fieldMappings ?? {},
      fileNamePattern: t.fileNamePattern ?? DEFAULT_FILE_NAME_PATTERN,
      format: t.format ?? 'docx',
      dateOnly: t.dateOnly ?? false,
      excelRepeat: t.excelRepeat,
    }))
    .sort((a, b) => {
      if (a.isBuiltin !== b.isBuiltin) return a.isBuiltin ? -1 : 1;
      return a.createdAt - b.createdAt;
    });
}

export async function getTemplate(id: string): Promise<StoredTemplate | undefined> {
  const db = await getDB();
  return db.get(STORE, id);
}

export interface NewTemplateInput {
  name: string;
  buffer: ArrayBuffer;
  isBuiltin?: boolean;
  id?: string;
  fieldMappings?: Record<string, string>;
  fileNamePattern?: string;
  format?: 'docx' | 'xlsx';
  dateOnly?: boolean;
  excelRepeat?: StoredTemplate['excelRepeat'];
}

export async function saveTemplate(input: NewTemplateInput): Promise<string> {
  const db = await getDB();
  const id = input.id ?? genId();
  const record: StoredTemplate = {
    id,
    name: input.name,
    isBuiltin: input.isBuiltin ?? false,
    buffer: input.buffer,
    createdAt: Date.now(),
    fieldMappings: input.fieldMappings ?? {},
    fileNamePattern: normalizeFileNamePattern(input.fileNamePattern),
    format: input.format ?? 'docx',
    dateOnly: input.dateOnly ?? false,
    excelRepeat: input.excelRepeat,
  };
  await db.put(STORE, record);
  return id;
}

export async function updateTemplateMappings(
  id: string,
  fieldMappings: Record<string, string>,
): Promise<void> {
  const db = await getDB();
  const existing = await db.get(STORE, id);
  if (!existing) throw new Error('模板不存在');
  await db.put(STORE, {
    ...existing,
    fieldMappings,
  });
}

/** 一次保存映射和命名规则，防止两项配置在上传模板库时出现不同步。 */
export async function updateTemplateSettings(
  id: string,
  settings: TemplateSettings,
): Promise<void> {
  const db = await getDB();
  const existing = await db.get(STORE, id);
  if (!existing) throw new Error('模板不存在');
  await db.put(STORE, {
    ...existing,
    fieldMappings: settings.fieldMappings ?? {},
    fileNamePattern: normalizeFileNamePattern(settings.fileNamePattern),
    dateOnly: settings.dateOnly ?? false,
    excelRepeat: settings.excelRepeat,
  });
}

export async function deleteTemplate(id: string): Promise<void> {
  const db = await getDB();
  const existing = await db.get(STORE, id);
  if (existing?.isBuiltin) {
    throw new Error('内置模板不能删除');
  }
  await db.delete(STORE, id);
}

export async function ensureBuiltinTemplates(): Promise<void> {
  const db = await getDB();
  // Remove the former built-in freight invoice from existing browser databases.
  await db.delete(STORE, REMOVED_BUILTIN_TEMPLATE_ID);

  const docketResponse = await fetch('./templates/docket-template.xlsx');
  if (!docketResponse.ok) throw new Error(`制单信息示例模板加载失败 HTTP ${docketResponse.status}`);
  const docketBuffer = await docketResponse.arrayBuffer();
  const docketExisting = await db.get(STORE, DOCKET_TEMPLATE_ID);
  await db.put(STORE, {
    id: DOCKET_TEMPLATE_ID,
    name: DOCKET_TEMPLATE_NAME,
    isBuiltin: true,
    format: 'xlsx',
    buffer: docketBuffer,
    createdAt: docketExisting?.createdAt ?? 0,
    fieldMappings: docketExisting?.fieldMappings ?? {},
    fileNamePattern: docketExisting?.fileNamePattern ?? DOCKET_REPEAT_PRESET.fileName,
    dateOnly: docketExisting?.dateOnly ?? false,
    excelRepeat: docketExisting ? docketExisting.excelRepeat : DOCKET_REPEAT_PRESET,
  });
}

function genId(): string {
  return 'tpl_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
}

function normalizeFileNamePattern(value: string | undefined): string {
  const trimmed = value?.trim();
  return trimmed || DEFAULT_FILE_NAME_PATTERN;
}
