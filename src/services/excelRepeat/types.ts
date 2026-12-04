export interface ExcelRepeatConfig {
  version: 1;
  splitFileBy?: string[];
  fileName?: string;
  regions: RepeatRegion[];
}

export interface RepeatRegion {
  id: string;
  sheet?: string;
  range: string;
  direction: 'right' | 'down';
  groupBy?: string[];
  orderBy?: string[];
  mergeDown?: string[];
  gap?: number;
  strictStyle?: boolean;
}

export interface EngineRecord {
  text: Record<string, string>;
  raw: Record<string, unknown>;
}

export interface Rect { top: number; left: number; bottom: number; right: number }
export interface LayoutCell { address: string; value: unknown; style?: unknown }
export interface LayoutMerge { range: string; rect: Rect }
export interface SheetLayout {
  name: string;
  cells: LayoutCell[];
  merges: LayoutMerge[];
  explicitRows?: Set<number>;
  explicitColumns?: Set<number>;
  validationRanges?: string[];
  conditionalRanges?: string[];
}
export interface RepeatFile { name: string; blob: Blob }
export type ParseConfigResult =
  | { ok: true; config: ExcelRepeatConfig; warnings: string[] }
  | { ok: false; errors: string[] };
