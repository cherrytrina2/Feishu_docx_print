import { useCallback, useEffect, useMemo, useState } from 'react';
import type { TemplateAuditReport } from '../phase1';
import { DEFAULT_FILE_NAME_PATTERN, type TemplateMeta, type TemplateSettings } from '../types';
import { DATE_ONLY_FORMAT } from '../core/dateOnly';
import { resolveFileNamePattern } from '../core/fileNamePattern';
import { parseExcelRepeatConfig } from '../services/excelRepeat/validate';
import type { ExcelRepeatConfig } from '../services/excelRepeat/types';
import type { RepeatRegion } from '../services/excelRepeat/types';
import { DOCKET_REPEAT_PRESET } from '../config/docketRepeat';
import { ExcelRepeatPreview } from './ExcelRepeatPreview';

interface TemplateMappingEditorProps {
  template: TemplateMeta | null;
  audit: TemplateAuditReport | null;
  fieldNames: string[];
  onSave: (templateId: string, settings: TemplateSettings) => Promise<void>;
  onSaveAndUpload?: (templateId: string, settings: TemplateSettings) => Promise<void>;
  onSimulate?: (templateId: string, settings: TemplateSettings) => Promise<{ files: Array<{ name: string; regions: Array<{ id: string; instanceCount: number; recordCount: number; titles: string[] }> }>; warnings: string[] }>;
  onDirtyChange?: (dirty: boolean) => void;
  templateBuffer?: ArrayBuffer;
  selectedRecordCount?: number;
}

export function TemplateMappingEditor({
  template,
  audit,
  fieldNames,
  onSave,
  onSaveAndUpload,
  onSimulate,
  onDirtyChange,
  templateBuffer,
  selectedRecordCount = 0,
}: TemplateMappingEditorProps) {
  const [draft, setDraft] = useState<Record<string, string>>({});
  const [fileNamePattern, setFileNamePattern] = useState(DEFAULT_FILE_NAME_PATTERN);
  const [dateOnly, setDateOnly] = useState(false);
  const [excelRepeatText, setExcelRepeatText] = useState('');
  const [repeatMode, setRepeatMode] = useState<'visual' | 'json'>('visual');
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState<string | null>(null);
  const [simulation, setSimulation] = useState<string[]>([]);
  const [activeRegionIndex, setActiveRegionIndex] = useState(0);
  const [mergeDownCandidates, setMergeDownCandidates] = useState<string[]>([]);
  const acceptMergeCandidates = useCallback((values: string[]) => setMergeDownCandidates(values), []);
  const templateId = template?.id ?? '';
  const tags = Array.isArray(audit?.tags) ? audit.tags : [];

  useEffect(() => {
    setDraft(template?.fieldMappings ?? {});
    setFileNamePattern(resolveFileNamePattern(template?.fileNamePattern, template?.excelRepeat));
    setDateOnly(template?.dateOnly ?? false);
    setExcelRepeatText(template?.excelRepeat !== undefined ? typeof template.excelRepeat === 'string' ? template.excelRepeat : JSON.stringify(template.excelRepeat, null, 2) : '');
    setActiveRegionIndex(0);
  }, [templateId, template?.fieldMappings, template?.dateOnly, template?.excelRepeat]);

  const fields = useMemo(() => {
    const safeFieldNames = Array.isArray(fieldNames) ? fieldNames : [];
    return [...new Set(safeFieldNames)].sort((a, b) => a.localeCompare(b, 'zh-Hans-CN'));
  }, [fieldNames]);
  const repeatParse = useMemo(() => excelRepeatText.trim() ? parseExcelRepeatConfig(excelRepeatText) : null, [excelRepeatText]);
  useEffect(() => {
    const original = JSON.stringify({ mappings: template?.fieldMappings ?? {}, pattern: resolveFileNamePattern(template?.fileNamePattern, template?.excelRepeat), dateOnly: template?.dateOnly ?? false, repeat: template?.excelRepeat });
    const current = JSON.stringify({ mappings: Object.fromEntries(Object.entries(draft).filter(([, value]) => value)), pattern: fileNamePattern.trim() || DEFAULT_FILE_NAME_PATTERN, dateOnly, repeat: excelRepeatText.trim() ? repeatParse?.ok ? repeatParse.config : excelRepeatText : undefined });
    onDirtyChange?.(original !== current);
  }, [draft, fileNamePattern, dateOnly, excelRepeatText, repeatParse, template, onDirtyChange]);
  const visualConfig = useMemo(() => {
    if (!excelRepeatText.trim()) return { version: 1 as const, regions: [] };
    return repeatParse?.ok ? repeatParse.config : null;
  }, [excelRepeatText, repeatParse]);
  const repeatFields = useMemo(() => [...new Set([
    ...tags.map((tag) => tag.name),
    ...Object.keys(template?.fieldMappings ?? {}),
    ...Object.values(template?.fieldMappings ?? {}),
    ...fields,
  ])].filter(Boolean).sort((a, b) => a.localeCompare(b, 'zh-Hans-CN')), [fields, tags, template?.fieldMappings]);

  const updateVisualConfig = (update: (config: ExcelRepeatConfig) => ExcelRepeatConfig) => {
    if (!visualConfig) return;
    setExcelRepeatText(JSON.stringify(update(visualConfig), null, 2));
  };

  const settings = (): TemplateSettings => {
    let excelRepeat: ExcelRepeatConfig | undefined;
    if (excelRepeatText.trim()) {
      if (!repeatParse?.ok) throw new Error(repeatParse?.errors.join('；') || '重复区域配置无效');
      excelRepeat = { ...repeatParse.config, fileName: fileNamePattern.trim() || DEFAULT_FILE_NAME_PATTERN };
    }
    return {
      fieldMappings: Object.fromEntries(Object.entries(draft).filter(([, value]) => value)),
      fileNamePattern: fileNamePattern.trim() || DEFAULT_FILE_NAME_PATTERN,
      dateOnly,
      excelRepeat,
    };
  };

  const handleSave = async () => {
    if (!template) return;
    setBusy(true);
    setMessage(null);
    try {
      await onSave(template.id, settings());
      setMessage('配置已保存');
    } catch (error) {
      setMessage(`保存失败：${error instanceof Error ? error.message : String(error)}`);
    } finally {
      setBusy(false);
    }
  };

  const handleSaveAndUpload = async () => {
    if (!template || !onSaveAndUpload) return;
    setBusy(true);
    setMessage(null);
    try {
      await onSaveAndUpload(template.id, settings());
      setMessage('配置已保存，请在模板库选择文件夹并确认上传');
    } catch (error) {
      setMessage(`保存失败：${error instanceof Error ? error.message : String(error)}`);
    } finally {
      setBusy(false);
    }
  };

  const handleSimulate = async () => {
    if (!template || !onSimulate) return;
    setBusy(true); setSimulation([]); setMessage(null);
    try {
      const result = await onSimulate(template.id, settings());
      setSimulation([
        ...result.files.map((file) => `${file.name}: ${file.regions.map((region) => `${region.id} ${region.instanceCount} 个区块 / ${region.recordCount} 条记录${region.titles.filter(Boolean).length ? `（${region.titles.filter(Boolean).join('、')}）` : ''}`).join('，')}`),
        ...result.warnings.map((warning) => `警告：${warning}`),
      ]);
    } catch (error) { setSimulation([`试算失败（导出将被中止）：${error instanceof Error ? error.message : String(error)}`]); }
    finally { setBusy(false); }
  };

  // 没有模板时显示提示
  if (!template) {
    return (
      <div className="mapping-editor no-print">
        <div className="panel-title">字段映射</div>
        <div className="mapping-hint">请先选择一个模板</div>
      </div>
    );
  }

  return (
    <div className="mapping-editor no-print">
      <div className="panel-title">字段映射</div>
      <div className="mapping-hint">
        {audit
          ? `这个模板里检测到 ${tags.length} 个占位符。可以把模板名映射到实际字段名，导出时会自动套用。`
          : '暂未读取到当前表字段；仍可保存已有映射、配置导出文件名，或上传模板。选中一条记录后可编辑字段映射。'}
      </div>
      <div className="mapping-list">
        {tags.map((tag) => (
          <div key={`${tag.kind}:${tag.name}`} className="mapping-row">
            <div className="mapping-tag">
              <span className="mapping-kind">{tag.kind}</span>
              <span className="mapping-name">{tag.raw}</span>
            </div>
            <select
              className="mapping-select"
              value={draft[tag.name] ?? ''}
              onChange={(e) =>
                setDraft((prev) => ({
                  ...prev,
                  [tag.name]: e.target.value,
                }))
              }
            >
              <option value="">保持同名</option>
              {fields.map((field) => (
                <option key={field} value={field}>
                  {field}
                </option>
              ))}
            </select>
          </div>
        ))}
      </div>
      <label className="filename-rule">
        <span className="filename-rule-title">导出文件名规则</span>
        <input
          value={fileNamePattern}
          onChange={(event) => {
            const value = event.target.value;
            setFileNamePattern(value);
            if (repeatParse?.ok) updateVisualConfig((config) => ({ ...config, fileName: value || undefined }));
          }}
          placeholder={DEFAULT_FILE_NAME_PATTERN}
          maxLength={120}
        />
        <span className="filename-rule-hint">使用 <code>{'{字段名}'}</code> 插入字段值；扩展名 <code>.{template.format === 'xlsx' ? 'xlsx' : 'docx'}</code> 会自动补上。</span>
      </label>
      <label className="date-only-setting">
        <span className="filename-rule-title">日期时间格式</span>
        <span className="date-only-option">
          <input type="checkbox" checked={dateOnly} onChange={(event) => setDateOnly(event.target.checked)} />
          日期、创建时间和修改时间字段仅导出日期（{DATE_ONLY_FORMAT}）
        </span>
      </label>
      {template.format === 'xlsx' && (
        <details className="repeat-config">
          <summary>分组与区块复制（高级）</summary>
          <div className="repeat-config-actions">
            <button type="button" className={repeatMode === 'visual' ? 'btn-primary btn-sm' : 'btn-secondary btn-sm'} onClick={() => {
              if (repeatMode === 'json' && excelRepeatText.trim() && !repeatParse?.ok) return setMessage(`请先修正 JSON：${repeatParse?.errors.join('；')}`);
              setMessage(null);
              if (repeatParse?.ok) setFileNamePattern(repeatParse.config.fileName ?? DEFAULT_FILE_NAME_PATTERN);
              setRepeatMode('visual');
            }}>可视化</button>
            <button type="button" className={repeatMode === 'json' ? 'btn-primary btn-sm' : 'btn-secondary btn-sm'} onClick={() => {
              if (repeatMode === 'visual' && !visualConfig) return setMessage('当前配置无法解析，请检查 JSON');
              setMessage(null); setRepeatMode('json');
            }}>JSON（高级）</button>
          </div>
          <div className="repeat-config-actions">
            <button type="button" className="btn-secondary btn-sm" onClick={applyDocketPreset}>
              填入制单示例配置
            </button>
            <button type="button" className="btn-secondary btn-sm" onClick={() => setExcelRepeatText('')}>清空配置</button>
          </div>
      {repeatMode === 'json' ? <textarea aria-label="Excel 重复区域 JSON 配置" value={excelRepeatText} onChange={(event) => {
        const value = event.target.value;
        setExcelRepeatText(value);
        const parsed = value.trim() ? parseExcelRepeatConfig(value) : null;
        if (parsed?.ok && parsed.config.fileName) setFileNamePattern(parsed.config.fileName);
      }} rows={12} spellCheck={false} /> : visualConfig && (
            <div className="repeat-visual-editor">
              <label className="filename-rule"><span className="filename-rule-title">分文件依据</span>
                <input list="repeat-field-options" value={(visualConfig.splitFileBy ?? []).join(', ')} placeholder="可留空；多个字段用逗号分隔" onChange={(event) => updateVisualConfig((config) => ({ ...config, splitFileBy: splitFields(event.target.value) }))} />
                {hasUnknownField(visualConfig.splitFileBy ?? [], repeatFields) && <small>有字段名称不在模板或表字段中（仅警告）。</small>}
              </label>
              <label className="filename-rule"><span className="filename-rule-title">导出文件名规则</span>
                <input value={fileNamePattern} onChange={(event) => {
                  const value = event.target.value;
                  setFileNamePattern(value);
                  updateVisualConfig((config) => ({ ...config, fileName: value || undefined }));
                }} placeholder={DEFAULT_FILE_NAME_PATTERN} />
                <select className="mapping-select" aria-label="插入文件名字段占位符" value="" onChange={(event) => { if (event.target.value) {
                  const value = `${fileNamePattern}{${event.target.value}}`;
                  setFileNamePattern(value);
                  updateVisualConfig((config) => ({ ...config, fileName: value }));
                } }}><option value="">插入字段占位符</option>{repeatFields.map((field) => <option key={field} value={field}>{field}</option>)}</select>
              </label>
              <datalist id="repeat-field-options">{repeatFields.map((field) => <option key={field} value={field} />)}</datalist>
              {visualConfig.regions.map((region, index) => <section className="repeat-region-card" key={`${index}:${region.id}`} onFocusCapture={() => setActiveRegionIndex(index)}>
                <div className="repeat-config-actions"><strong>{region.id || `区域 ${index + 1}`}</strong>
                  <button type="button" className="btn-secondary btn-sm" disabled={!index} onClick={() => updateVisualConfig((config) => { const regions = [...config.regions]; [regions[index - 1], regions[index]] = [regions[index], regions[index - 1]]; return { ...config, regions }; })}>上移</button>
                  <button type="button" className="btn-secondary btn-sm" disabled={index === visualConfig.regions.length - 1} onClick={() => updateVisualConfig((config) => { const regions = [...config.regions]; [regions[index + 1], regions[index]] = [regions[index], regions[index + 1]]; return { ...config, regions }; })}>下移</button>
                  <button type="button" className="btn-danger btn-sm" onClick={() => updateVisualConfig((config) => ({ ...config, regions: config.regions.filter((_, i) => i !== index) }))}>删除</button>
                </div>
                <label className="filename-rule"><span>区域 ID</span><input value={region.id} onChange={(event) => updateVisualConfig((config) => ({ ...config, regions: config.regions.map((item, i) => i === index ? { ...item, id: event.target.value } : item) }))} /></label>
                <label className="filename-rule"><span>A1 范围</span><input placeholder="例如 A10:F10" value={region.range} onChange={(event) => updateVisualConfig((config) => ({ ...config, regions: config.regions.map((item, i) => i === index ? { ...item, range: event.target.value } : item) }))} /></label>
                <label className="filename-rule"><span>方向</span><select className="mapping-select" value={region.direction} onChange={(event) => updateVisualConfig((config) => ({ ...config, regions: config.regions.map((item, i) => i === index ? directionChange(item, event.target.value as 'right' | 'down') : item) }))}><option value="down">向下</option><option value="right">向右</option></select></label>
                <label className="filename-rule"><span>分组字段</span><input list="repeat-field-options" value={(region.groupBy ?? []).join(', ')} placeholder="逗号分隔；留空表示每条记录一份" onChange={(event) => updateRegion(index, { groupBy: splitFields(event.target.value) })} />{hasUnknownField(region.groupBy ?? [], repeatFields) && <small>有字段名称不在模板或表字段中（仅警告）。</small>}</label>
                <label className="filename-rule"><span>排序字段（按选择顺序）</span><input list="repeat-field-options" value={(region.orderBy ?? []).join(', ')} onChange={(event) => updateRegion(index, { orderBy: splitFields(event.target.value) })} />{hasUnknownField(region.orderBy ?? [], repeatFields) && <small>有字段名称不在模板或表字段中（仅警告）。</small>}</label>
                {region.direction === 'down' ? <label className="filename-rule"><span>纵向合并列</span><input list="merge-down-options" value={(region.mergeDown ?? []).join(', ')} onChange={(event) => updateRegion(index, { mergeDown: splitFields(event.target.value) })} /><datalist id="merge-down-options">{mergeDownCandidates.map((field) => <option key={field} value={field} />)}</datalist></label> : <label className="filename-rule"><span>区块间隔列数</span><input type="number" min="0" step="1" value={region.gap ?? 0} onChange={(event) => updateRegion(index, { gap: Math.max(0, Number(event.target.value) || 0) })} /></label>}
                <label className="date-only-option"><input type="checkbox" checked={Boolean(region.strictStyle)} onChange={(event) => updateRegion(index, { strictStyle: event.target.checked })} />空白单元格已有样式时也报错</label>
              </section>)}
              <div className="repeat-config-actions">
                <button type="button" className="btn-secondary btn-sm" onClick={() => updateVisualConfig((config) => ({ ...config, regions: [...config.regions, { id: nextRegionId(config.regions), range: 'A1:A1', direction: 'down' }] }))}>新增区域</button>
                <button type="button" className="btn-secondary btn-sm" onClick={applyDocketPreset}>填入制单示例配置</button>
              </div>
              {visualConfig.regions.length > 0 && <ExcelRepeatPreview buffer={templateBuffer} config={visualConfig} activeIndex={activeRegionIndex} onChange={(index, patch) => updateRegion(index, patch)} onMergeCandidates={acceptMergeCandidates} />}
              <button type="button" className="btn-secondary btn-sm" onClick={handleSimulate} disabled={busy || !onSimulate || selectedRecordCount < 1}>{busy ? '试算中…' : '试算（不下载）'}</button>
              {selectedRecordCount < 1 && <span className="filename-rule-hint">请先在多维表格中选择至少一条记录。</span>}
              {simulation.length > 0 && <ul className="mapping-message">{simulation.map((line, index) => <li key={`${index}:${line}`}>{line}</li>)}</ul>}
            </div>
          )}
          {repeatParse && !repeatParse.ok && <ul className="mapping-message-error">{repeatParse.errors.map((error) => <li key={error}>{error}</li>)}</ul>}
          {repeatParse?.ok && repeatParse.warnings.length > 0 && <ul className="mapping-message">{repeatParse.warnings.map((warning) => <li key={warning}>{warning}</li>)}</ul>}
          <span className="filename-rule-hint">留空并保存可关闭重复区域导出。配置仅在模板为 .xlsx 时生效。</span>
        </details>
      )}
      <div className="mapping-actions">
        <button type="button" className="btn-primary btn-sm" onClick={handleSave} disabled={busy}>
          {busy ? '保存中...' : '保存配置'}
        </button>
        {onSaveAndUpload && (
          <button
            type="button"
            className="btn-secondary btn-sm"
            onClick={handleSaveAndUpload}
            disabled={busy}
            title="保存映射和命名规则后，在模板库中选择一级文件夹上传"
          >
            {busy ? '准备中...' : '保存并选择文件夹上传'}
          </button>
        )}
      </div>
      {message && <div className={message.startsWith('保存失败') ? 'mapping-message mapping-message-error' : 'mapping-message'}>{message}</div>}
    </div>
  );

  function updateRegion(index: number, patch: Partial<RepeatRegion>) {
    updateVisualConfig((config) => ({ ...config, regions: config.regions.map((region, i) => i === index ? { ...region, ...patch } : region) }));
  }

  function applyDocketPreset() {
    setFileNamePattern(DOCKET_REPEAT_PRESET.fileName ?? DEFAULT_FILE_NAME_PATTERN);
    setExcelRepeatText(JSON.stringify(DOCKET_REPEAT_PRESET, null, 2));
  }
}

function splitFields(value: string): string[] { return value.split(',').map((item) => item.trim()).filter(Boolean); }
function hasUnknownField(values: string[], candidates: string[]): boolean { return values.some((value) => !candidates.includes(value)); }
function nextRegionId(regions: RepeatRegion[]): string { let index = 1; while (regions.some((region) => region.id === `region-${index}`)) index++; return `region-${index}`; }
function directionChange(region: RepeatRegion, direction: 'right' | 'down'): RepeatRegion {
  const next = { ...region, direction };
  if (direction === 'right') delete next.mergeDown;
  else delete next.gap;
  return next;
}
