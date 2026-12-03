/**
 * Documents panel office → PDF conversion.
 *
 * Preferred path: Gotenberg (`GOTENBERG_URL` → POST /forms/libreoffice/convert).
 * Keep the Gotenberg container on the internal Docker network only (no published port).
 *
 * Fallback (dev only): if `GOTENBERG_URL` is unset, uses in-process `soffice` when
 * present on PATH. LibreOffice is NOT installed in the API image — deploy Gotenberg.
 */

import { convertOfficeToPdf } from './libreoffice';

export const DEFAULT_GOTENBERG_TIMEOUT_MS: number = 60_000;
export const DEFAULT_GOTENBERG_MAX_OUTPUT_BYTES: number = 50 * 1024 * 1024;

/** Extensions accepted by the Documents conversion route (LibreOffice family). */
export const GOTENBERG_CONVERT_EXTENSIONS: ReadonlySet<string> = new Set([
  'pptx',
  'ppt',
  'odp',
  'docx',
  'doc',
  'odt',
  'xlsx',
  'xls',
  'ods',
]);

export class GotenbergUnavailableError extends Error {
  override readonly name = 'GotenbergUnavailableError';
}

export class GotenbergConversionError extends Error {
  override readonly name = 'GotenbergConversionError';
  constructor(
    message: string,
    readonly status?: number,
  ) {
    super(message);
  }
}

function readPositiveIntEnv(name: string, fallback: number): number {
  const raw = process.env[name];
  if (raw == null || raw.trim() === '') {
    return fallback;
  }
  const parsed = Number.parseInt(raw, 10);
  return Number.isFinite(parsed) && parsed > 0 ? parsed : fallback;
}

export function getGotenbergUrl(): string | null {
  const raw = process.env.GOTENBERG_URL?.trim();
  if (!raw) {
    return null;
  }
  return raw.replace(/\/+$/, '');
}

export function getGotenbergTimeoutMs(): number {
  return readPositiveIntEnv('GOTENBERG_TIMEOUT_MS', DEFAULT_GOTENBERG_TIMEOUT_MS);
}

export function getGotenbergMaxOutputBytes(): number {
  return readPositiveIntEnv('GOTENBERG_MAX_OUTPUT_BYTES', DEFAULT_GOTENBERG_MAX_OUTPUT_BYTES);
}

export function isGotenbergConvertibleExtension(extension: string): boolean {
  return GOTENBERG_CONVERT_EXTENSIONS.has(extension.toLowerCase());
}

/**
 * Convert an office buffer to PDF via Gotenberg.
 * `filename` must include a real extension so LibreOffice infers the format.
 */
export async function convertOfficeToPdfWithGotenberg(
  buffer: Buffer,
  filename: string,
): Promise<Buffer> {
  const base = getGotenbergUrl();
  if (!base) {
    throw new GotenbergUnavailableError('GOTENBERG_URL is not configured');
  }

  const safeName = filename.replace(/[/\\]/g, '_').trim() || 'document.bin';
  const form = new FormData();
  form.append('files', new Blob([new Uint8Array(buffer)]), safeName);

  const timeoutMs = getGotenbergTimeoutMs();
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);

  try {
    const response = await fetch(`${base}/forms/libreoffice/convert`, {
      method: 'POST',
      body: form,
      signal: controller.signal,
    });

    if (!response.ok) {
      const detail = await response.text().catch(() => '');
      throw new GotenbergConversionError(
        `Gotenberg conversion failed (${response.status})${detail ? `: ${detail.slice(0, 200)}` : ''}`,
        response.status,
      );
    }

    const maxBytes = getGotenbergMaxOutputBytes();
    const lengthHeader = response.headers.get('content-length');
    if (lengthHeader) {
      const declared = Number.parseInt(lengthHeader, 10);
      if (Number.isFinite(declared) && declared > maxBytes) {
        throw new GotenbergConversionError(
          `PDF output ${declared} bytes exceeds cap ${maxBytes}`,
          413,
        );
      }
    }

    const arrayBuffer = await response.arrayBuffer();
    if (arrayBuffer.byteLength > maxBytes) {
      throw new GotenbergConversionError(
        `PDF output ${arrayBuffer.byteLength} bytes exceeds cap ${maxBytes}`,
        413,
      );
    }

    return Buffer.from(arrayBuffer);
  } catch (error) {
    if (error instanceof GotenbergUnavailableError || error instanceof GotenbergConversionError) {
      throw error;
    }
    if (error instanceof Error && error.name === 'AbortError') {
      throw new GotenbergConversionError(
        `Gotenberg conversion timed out after ${timeoutMs}ms`,
        504,
      );
    }
    throw new GotenbergConversionError(
      error instanceof Error ? error.message : 'Gotenberg conversion failed',
    );
  } finally {
    clearTimeout(timer);
  }
}

/**
 * Documents conversion entry point: Gotenberg when configured, else in-process
 * `soffice` on PATH (not installed in the Docker image).
 */
export async function convertOfficeDocumentToPdf(
  buffer: Buffer,
  filename: string,
  extensionHint: string,
): Promise<Buffer> {
  if (getGotenbergUrl()) {
    return convertOfficeToPdfWithGotenberg(buffer, filename);
  }
  return convertOfficeToPdf(buffer, extensionHint);
}
