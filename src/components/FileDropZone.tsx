import React, { useRef, useState } from 'react';
import { Upload, X, FileSpreadsheet } from 'lucide-react';

interface FileDropZoneProps {
  label: string;
  description: string;
  requirement: 'Required' | 'Optional';
  accept: string;
  file: File | null;
  onFileChange: (file: File | null) => void;
  disabled?: boolean;
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export const FileDropZone: React.FC<FileDropZoneProps> = ({
  label,
  description,
  requirement,
  accept,
  file,
  onFileChange,
  disabled = false,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setDragging(false);
    if (disabled) return;
    const dropped = e.dataTransfer.files?.[0];
    if (dropped) onFileChange(dropped);
  };

  return (
    <div
      onDragOver={(e) => {
        e.preventDefault();
        if (!disabled) setDragging(true);
      }}
      onDragLeave={() => setDragging(false)}
      onDrop={handleDrop}
      onClick={() => !disabled && inputRef.current?.click()}
      role="button"
      tabIndex={disabled ? -1 : 0}
      onKeyDown={(e) => {
        if (!disabled && (e.key === 'Enter' || e.key === ' ')) {
          e.preventDefault();
          inputRef.current?.click();
        }
      }}
      className={`group relative flex items-center justify-between gap-4 rounded-lg border px-4 py-3.5 transition-colors cursor-pointer select-none ${
        disabled ? 'opacity-60 cursor-not-allowed bg-slate-50 border-slate-200' :
        dragging
          ? 'border-teal-600 bg-teal-50/40'
          : file
          ? 'border-emerald-600/40 bg-emerald-50/25 hover:border-emerald-600/70'
          : 'border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50/60'
      }`}
    >
      <input
        ref={inputRef}
        type="file"
        accept={accept}
        className="hidden"
        disabled={disabled}
        onChange={(e) => {
          const picked = e.target.files?.[0] ?? null;
          if (picked) onFileChange(picked);
          e.target.value = '';
        }}
      />

      <div className="flex items-start gap-3 min-w-0">
        <div
          className={`mt-0.5 flex h-9 w-9 shrink-0 items-center justify-center rounded-md border ${
            file
              ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
              : 'border-slate-200 bg-slate-50 text-slate-500 group-hover:text-slate-700'
          }`}
        >
          {file ? <FileSpreadsheet className="h-4 w-4" /> : <Upload className="h-4 w-4" />}
        </div>

        <div className="min-w-0">
          <div className="flex items-center gap-2">
            <span className="text-sm font-semibold text-slate-900 truncate">{label}</span>
          </div>
          <div className="mt-0.5 flex items-center gap-1.5 text-xs text-slate-500">
            <span className={requirement === 'Required' ? 'font-medium text-teal-700' : 'text-slate-500'}>
              {requirement}
            </span>
            <span aria-hidden="true">·</span>
            <span className="truncate">{description}</span>
          </div>
          {file ? (
            <div className="mt-1.5 flex items-center gap-2 text-xs font-mono text-slate-800">
              <span className="truncate font-medium">{file.name}</span>
              <span aria-hidden="true" className="text-slate-400">·</span>
              <span className="shrink-0 text-slate-500 tabular-nums">{formatBytes(file.size)}</span>
            </div>
          ) : (
            <div className="mt-1.5 text-xs text-slate-400">
              Drop file here or click to browse
            </div>
          )}
        </div>
      </div>

      {file && !disabled && (
        <button
          type="button"
          title="Remove file"
          aria-label={`Remove ${label}`}
          onClick={(e) => {
            e.stopPropagation();
            onFileChange(null);
          }}
          className="flex h-8 w-8 shrink-0 items-center justify-center rounded-md text-slate-400 hover:bg-slate-200/60 hover:text-slate-700 transition-colors"
        >
          <X className="h-4 w-4" />
        </button>
      )}
    </div>
  );
};
