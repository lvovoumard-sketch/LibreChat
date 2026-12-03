import { useEffect, useMemo, useState } from 'react';
import { Spinner } from '@librechat/client';
import { useLocalize } from '~/hooks';
import { logger } from '~/utils';
import { cn } from '~/utils';

type SheetData = {
  name: string;
  rows: string[][];
};

export default function XlsxViewer({ blob }: { blob: Blob }) {
  const localize = useLocalize();
  const [sheets, setSheets] = useState<SheetData[]>([]);
  const [active, setActive] = useState(0);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    let cancelled = false;
    const load = async () => {
      setLoading(true);
      setError(false);
      try {
        const XLSX = await import('xlsx');
        const buffer = await blob.arrayBuffer();
        const workbook = XLSX.read(buffer, { type: 'array' });
        const parsed: SheetData[] = workbook.SheetNames.map((name) => {
          const sheet = workbook.Sheets[name];
          const rows = XLSX.utils.sheet_to_json<string[]>(sheet, {
            header: 1,
            defval: '',
            raw: false,
          }) as string[][];
          return { name, rows: rows.slice(0, 500) };
        });
        if (!cancelled) {
          setSheets(parsed);
          setActive(0);
        }
      } catch (err) {
        logger.error('[Documents] XLSX load failed', err);
        if (!cancelled) {
          setError(true);
        }
      } finally {
        if (!cancelled) {
          setLoading(false);
        }
      }
    };
    void load();
    return () => {
      cancelled = true;
    };
  }, [blob]);

  const current = sheets[active];
  const header = useMemo(() => current?.rows[0] ?? [], [current]);
  const body = useMemo(() => current?.rows.slice(1) ?? [], [current]);

  if (loading) {
    return (
      <div className="flex h-full items-center justify-center">
        <Spinner className="size-8" />
      </div>
    );
  }
  if (error || !current) {
    return (
      <p className="text-text-secondary flex h-full items-center justify-center p-4 text-sm">
        {localize('com_ui_doc_preview_error')}
      </p>
    );
  }

  return (
    <div className="flex h-full min-h-0 flex-col">
      {sheets.length > 1 && (
        <div className="border-border-light flex shrink-0 gap-1 overflow-x-auto border-b px-2 py-1.5">
          {sheets.map((sheet, index) => (
            <button
              key={sheet.name}
              type="button"
              onClick={() => setActive(index)}
              className={cn(
                'rounded-theme-control px-3 py-1 text-xs whitespace-nowrap transition-colors',
                index === active
                  ? 'bg-surface-active text-text-primary'
                  : 'text-text-secondary hover:bg-surface-hover',
              )}
            >
              {sheet.name}
            </button>
          ))}
        </div>
      )}
      <div className="min-h-0 flex-1 overflow-auto">
        <table className="text-text-primary min-w-full border-collapse text-sm">
          <thead className="bg-surface-primary-alt sticky top-0 z-[1]">
            <tr>
              {header.map((cell, i) => (
                <th
                  key={i}
                  className="border-border-light border-b px-3 py-2 text-start font-medium whitespace-nowrap"
                >
                  {String(cell ?? '')}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {body.map((row, ri) => (
              <tr key={ri} className="odd:bg-surface-primary-alt/40">
                {header.map((_, ci) => (
                  <td
                    key={ci}
                    className="border-border-light border-b px-3 py-1.5 align-top whitespace-pre-wrap"
                  >
                    {String(row[ci] ?? '')}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}
