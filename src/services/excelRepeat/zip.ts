import PizZip from 'pizzip';
import type { RepeatFile } from './types';

export async function createRepeatZip(files: RepeatFile[], templateName: string): Promise<RepeatFile> {
  const zip = new PizZip();
  for (const file of files) zip.file(file.name, await file.blob.arrayBuffer());
  return { name: `${templateName.replace(/[\\/:*?"<>|]/g, '_')}.zip`, blob: zip.generate({ type: 'blob', mimeType: 'application/zip' }) };
}
