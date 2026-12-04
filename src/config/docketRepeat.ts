import type { ExcelRepeatConfig } from '../services/excelRepeat/types';

export const DOCKET_REPEAT_PRESET: ExcelRepeatConfig = {
  version: 1,
  splitFileBy: ['主单发货人-打单', '末端代理-打单'],
  fileName: '制单信息_{MAWB|join:sep=_}',
  regions: [
    { id: 'hawb-blocks', range: 'J1:R4', direction: 'right', groupBy: ['发货人', '收货人', '通知人'] },
    { id: 'cargo-rows', range: 'A7:Q7', direction: 'down', orderBy: ['MAWB'], mergeDown: ['MAWB'] },
  ],
};
