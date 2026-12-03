import { useMemo } from 'react';

function parseCsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    const next = text[i + 1];
    if (inQuotes) {
      if (char === '"' && next === '"') {
        cell += '"';
        i++;
      } else if (char === '"') {
        inQuotes = false;
      } else {
        cell += char;
      }
      continue;
    }
    if (char === '"') {
      inQuotes = true;
      continue;
    }
    if (char === ',' || char === '\t') {
      row.push(cell);
      cell = '';
      continue;
    }
    if (char === '\n' || (char === '\r' && next === '\n')) {
      row.push(cell);
      cell = '';
      rows.push(row);
      row = [];
      if (char === '\r') {
        i++;
      }
      continue;
    }
    if (char === '\r') {
      row.push(cell);
      cell = '';
      rows.push(row);
      row = [];
      continue;
    }
    cell += char;
  }
  if (cell.length > 0 || row.length > 0) {
    row.push(cell);
    rows.push(row);
  }
  return rows.filter((r) => r.some((c) => c.length > 0));
}

export default function CsvViewer({ text }: { text: string }) {
  const rows = useMemo(() => parseCsv(text).slice(0, 500), [text]);
  if (rows.length === 0) {
    return (
      <p className="text-text-secondary p-4 text-sm">—</p>
    );
  }
  const [header, ...body] = rows;

  return (
    <div className="h-full overflow-auto">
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
    </div>
  );
}
