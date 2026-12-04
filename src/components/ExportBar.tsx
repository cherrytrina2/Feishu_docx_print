interface ExportBarProps {
  format: 'docx' | 'xlsx';
  recordCount: number;
  onDownload: () => void;
  onDownloadAll?: () => void;
  onPrint: () => void;
  disabled: boolean;
  busy: boolean;
  repeatEnabled?: boolean;
}

export function ExportBar({
  format,
  recordCount,
  onDownload,
  onDownloadAll,
  onPrint,
  disabled,
  busy,
  repeatEnabled = false,
}: ExportBarProps) {
  const isMulti = recordCount > 1;
  const kind = format === 'xlsx' ? 'Excel' : 'Word';

  return (
    <div className="export-bar">
      <button
        type="button"
        onClick={onDownload}
        disabled={disabled || busy}
        className="btn-primary"
      >
        {busy ? '生成中…' : repeatEnabled ? '批量导出' : isMulti ? `逐条下载 ${kind}` : `生成并下载 ${kind}`}
      </button>
      {format === 'docx' && isMulti && onDownloadAll && (
        <button
          type="button"
          onClick={onDownloadAll}
          disabled={disabled || busy}
          className="btn-secondary"
        >
          合并为一个 docx
        </button>
      )}
      {format === 'docx' && <button
        type="button"
        onClick={onPrint}
        disabled={disabled || busy}
        className="btn-secondary"
      >
        打印预览
      </button>}
    </div>
  );
}
