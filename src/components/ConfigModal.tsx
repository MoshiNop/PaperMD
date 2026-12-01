import { Check, Copy, Download, Upload, X } from 'lucide-react';
import { type ChangeEvent, useEffect, useState } from 'react';
import type { MarkdownDocxOptions } from '../core/types';

interface ConfigModalProps {
  open: boolean;
  options: MarkdownDocxOptions;
  onClose: () => void;
  onApply: (next: MarkdownDocxOptions) => void;
}

export function ConfigModal({ open, options, onClose, onApply }: ConfigModalProps) {
  const [rawJson, setRawJson] = useState('');
  const [parseError, setParseError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (open) {
      setRawJson(JSON.stringify(options, null, 2));
      setParseError(null);
      setCopied(false);
    }
  }, [open, options]);

  if (!open) return null;

  const handleApply = () => {
    try {
      const parsed = JSON.parse(rawJson);
      if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
        setParseError('Configuration must be a JSON object.');
        return;
      }
      onApply(parsed as MarkdownDocxOptions);
      onClose();
    } catch (err) {
      setParseError(err instanceof Error ? err.message : 'Invalid JSON syntax');
    }
  };

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(rawJson);
      setCopied(true);
      setTimeout(() => setCopied(false), 1800);
    } catch {
      setParseError('Clipboard write failed in this browser context.');
    }
  };

  const handleDownloadJson = () => {
    const blob = new Blob([rawJson], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'papermd-config.json';
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleUploadFile = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const text = await file.text();
    setRawJson(text);
    setParseError(null);
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="config-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 backdrop-blur-xs p-3 sm:p-4"
    >
      <div className="w-full max-w-2xl rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 shadow-xl flex flex-col max-h-[90dvh] sm:max-h-[85vh]">
        <div className="flex items-center justify-between px-4 sm:px-5 py-3.5 sm:py-4 border-b border-slate-200 dark:border-slate-800">
          <div className="min-w-0 pr-2">
            <h2
              id="config-modal-title"
              className="text-base font-semibold text-slate-900 dark:text-slate-100"
            >
              PaperMD Config JSON
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5 truncate">
              Use with <code className="font-mono">papermd -c config.json</code> in the CLI
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close config dialog"
            className="min-w-[36px] min-h-[36px] flex items-center justify-center p-1.5 rounded-md text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 dark:text-slate-400 shrink-0 cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 sm:p-5 flex-1 overflow-hidden flex flex-col gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <label className="inline-flex items-center gap-1.5 px-3 py-2 sm:py-1.5 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 cursor-pointer transition-colors">
              <Upload className="w-3.5 h-3.5" aria-hidden="true" />
              Load JSON file
              <input
                type="file"
                accept=".json,application/json"
                onChange={handleUploadFile}
                className="sr-only"
              />
            </label>
            <button
              type="button"
              onClick={handleDownloadJson}
              className="inline-flex items-center gap-1.5 px-3 py-2 sm:py-1.5 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              Save JSON
            </button>
            <button
              type="button"
              onClick={handleCopy}
              className="inline-flex items-center gap-1.5 px-3 py-2 sm:py-1.5 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors cursor-pointer"
            >
              {copied ? (
                <>
                  <Check className="w-3.5 h-3.5 text-emerald-600" aria-hidden="true" />
                  Copied
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                  Copy JSON
                </>
              )}
            </button>
          </div>

          <textarea
            aria-label="Configuration JSON editor"
            value={rawJson}
            onChange={(e) => {
              setRawJson(e.target.value);
              setParseError(null);
            }}
            spellCheck={false}
            className="flex-1 min-h-[200px] sm:min-h-[280px] w-full p-3.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono text-xs leading-relaxed text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-blue-500/40 resize-none"
          />

          {parseError && (
            <p className="text-xs text-red-600 dark:text-red-400" role="alert">
              {parseError}
            </p>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 px-4 sm:px-5 py-3.5 border-t border-slate-200 dark:border-slate-800">
          <button
            type="button"
            onClick={onClose}
            className="min-h-[40px] sm:min-h-0 px-4 py-2 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={handleApply}
            className="min-h-[40px] sm:min-h-0 px-4 py-2 text-xs font-medium rounded-md bg-blue-700 hover:bg-blue-800 text-white transition-colors cursor-pointer"
          >
            Apply Config
          </button>
        </div>
      </div>
    </div>
  );
}
