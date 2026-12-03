import { useEffect, useMemo, useState } from 'react';
import { Spinner } from '@librechat/client';
import { useLocalize } from '~/hooks';
import { logger, cn } from '~/utils';
import UnavailableViewer from './UnavailableViewer';

type SheetData = {
  name: string;
  rows: string[][];
};

const MAX_ROWS = 500;
const MAX_COLS = 64;

function normalizeRows(rows: unknown[][]): string[][] {
  const limited = rows.slice(0, MAX_ROWS).map((row) =>
    (Array.isArray(row) ? row : []).slice(0, MAX_COLS).map((cell) => {
      if (cell == null) {
        return '';
      }
      if (cell instanceof Date) {
        return cell.toLocaleString();
      }
      return String(cell);
    }),
  );
  const width = Math.max(1, ...limited.map((row) => row.length), 1);
  return limited.map((row) => {
    if (row.length >= width) {
      return row;
    }
    return [...row, ...Array.from({ length: width - row.length }, () => '')];
  });
}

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
        const workbook = XLSX.read(buffer, {
          type: 'array',
          cellDates: true,
          dense: false,
        });
        if (workbook.SheetNames.length === 0) {
          throw new Error('Workbook has no sheets');
        }
        const parsed: SheetData[] = workbook.SheetNames.map((name) => {
          const sheet = workbook.Sheets[name];
          const raw = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
            header: 1,
            defval: '',
            raw: false,
            blankrows: false,
          }) as unknown[][];
          return { name, rows: normalizeRows(raw) };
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
  const header = useMemo(() => current?.rows[0] ?? [''], [current]);
  const body = useMemo(() => current?.rows.slice(1) ?? [], [current]);

  if (loading) {
    return (
      <div className="flex h-full items-center justify-center">
        <Spinner className="size-8" />
      </div>
    );
  }
  if (error || current == null) {
    return <UnavailableViewer reason="error" />;
  }

  return (
    <div className="flex h-full min-h-0 flex-col">
      <div
        className="border-border-light flex shrink-0 gap-1 overflow-x-auto border-b px-2 py-1.5"
        role="tablist"
        aria-label={localize('com_ui_doc_sheets')}
      >
        {sheets.map((sheet, index) => (
          <button
            key={`${sheet.name}-${index}`}
            type="button"
            role="tab"
            aria-selected={index === active}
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
      <div className="min-h-0 flex-1 overflow-auto">
        {current.rows.length === 0 ? (
          <p className="text-text-secondary p-4 text-sm">{localize('com_ui_nothing_found')}</p>
        ) : (
          <table className="text-text-primary min-w-full border-collapse text-sm">
            <thead className="bg-surface-primary-alt sticky top-0 z-[1]">
              <tr>
                {header.map((cell, i) => (
                  <th
                    key={i}
                    className="border-border-light border-b px-3 py-2 text-start font-medium whitespace-nowrap"
                  >
                    {cell}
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
                      {row[ci] ?? ''}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}
