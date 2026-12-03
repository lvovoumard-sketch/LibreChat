import { createHash } from 'crypto';
import { mkdir, readFile, writeFile, rename, unlink } from 'fs/promises';
import { join } from 'path';

/**
 * Disk cache for Gotenberg PDF conversions.
 * Keyed by a stable id (file_id or remote URL hash) plus a content fingerprint.
 */

const inflight = new Map<string, Promise<Buffer>>();

function cacheRoot(): string {
  const configured = process.env.OFFICE_PDF_CACHE_DIR?.trim();
  if (configured) {
    return configured;
  }
  return join(process.cwd(), 'uploads', '.office-pdf-cache');
}

export function officePdfCacheKey(id: string, fingerprint: string): string {
  return createHash('sha256').update(`${id}\0${fingerprint}`).digest('hex');
}

function cachePath(key: string): string {
  return join(cacheRoot(), `${key}.pdf`);
}

export async function readOfficePdfCache(key: string): Promise<Buffer | null> {
  try {
    return await readFile(cachePath(key));
  } catch {
    return null;
  }
}

export async function writeOfficePdfCache(key: string, pdf: Buffer): Promise<void> {
  const dir = cacheRoot();
  await mkdir(dir, { recursive: true });
  const target = cachePath(key);
  const temp = `${target}.${process.pid}.${Date.now()}.tmp`;
  await writeFile(temp, pdf);
  try {
    await rename(temp, target);
  } catch {
    await unlink(temp).catch(() => undefined);
    throw new Error('Failed to commit office PDF cache entry');
  }
}

/**
 * Returns cached PDF or runs `produce`, deduping concurrent work for the same key.
 */
export async function getOrConvertOfficePdf(
  key: string,
  produce: () => Promise<Buffer>,
): Promise<Buffer> {
  const cached = await readOfficePdfCache(key);
  if (cached) {
    return cached;
  }

  const existing = inflight.get(key);
  if (existing) {
    return existing;
  }

  const pending = (async () => {
    const again = await readOfficePdfCache(key);
    if (again) {
      return again;
    }
    const pdf = await produce();
    await writeOfficePdfCache(key, pdf).catch(() => undefined);
    return pdf;
  })().finally(() => {
    inflight.delete(key);
  });

  inflight.set(key, pending);
  return pending;
}
