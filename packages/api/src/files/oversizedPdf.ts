import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { logger } from '@librechat/data-schemas';
import { FileSources, mbToBytes } from 'librechat-data-provider';
import type { IMongoFile } from '@librechat/data-schemas';
import type { ServerRequest, StrategyFunctions } from '~/types';
import { configuredRequestBudget } from '~/utils/timeouts';
import { parseDocument } from '~/files/documents/crud';
import { getFileStream } from '~/files/encode/utils';

/** Default OpenRouter / OpenAI-like native PDF cap when PROVIDER_PDF_MAX_MB is unset. */
export const DEFAULT_PROVIDER_PDF_MAX_MB = 10;

/**
 * Base64 expands payload size by ~4/3. Keep a small headroom under the configured cap so a
 * file that is “just under” the raw limit is still diverted before the provider rejects it.
 */
export const PROVIDER_PDF_BASE64_SAFETY = 0.96;

const oversizedPdfInFlight = new Map<string, Promise<void>>();

export class OversizedPdfEmptyTextError extends Error {
  readonly code = 'OVERSIZED_PDF_EMPTY_TEXT';

  constructor(filename: string) {
    super(
      `Le PDF « ${filename} » dépasse la limite d'envoi direct au fournisseur et ne contient pas de texte extractible (PDF scanné ?). Réduisez sa taille ou fournissez un PDF avec du texte sélectionnable.`,
    );
    this.name = 'OversizedPdfEmptyTextError';
  }
}

export function getProviderPdfMaxMb(): number {
  const raw = process.env.PROVIDER_PDF_MAX_MB?.trim();
  if (!raw) {
    return DEFAULT_PROVIDER_PDF_MAX_MB;
  }
  const parsed = Number(raw);
  if (!Number.isFinite(parsed) || parsed <= 0) {
    return DEFAULT_PROVIDER_PDF_MAX_MB;
  }
  return parsed;
}

export function getProviderPdfMaxBytes(): number {
  return mbToBytes(getProviderPdfMaxMb());
}

/**
 * Whether a PDF's real byte size should leave the native document path.
 * Compares the stored file size against PROVIDER_PDF_MAX_MB with a small base64 safety margin.
 */
export function exceedsProviderPdfLimit(fileBytes: number | null | undefined): boolean {
  if (fileBytes == null || !Number.isFinite(fileBytes) || fileBytes <= 0) {
    return false;
  }
  const maxBytes = getProviderPdfMaxBytes();
  const effectiveLimit = Math.floor(maxBytes * PROVIDER_PDF_BASE64_SAFETY);
  return fileBytes > effectiveLimit;
}

export function formatOversizedPdfNote(filename: string, fileBytes: number): string {
  const sizeMb = Math.max(1, Math.round(fileBytes / (1024 * 1024)));
  return `[Fichier volumineux : ${filename} (${sizeMb} Mo) — seul le texte est analysé, pas les images]`;
}

function isProviderBoundPdf(
  file: Pick<IMongoFile, 'type' | 'llmDeliveryPath' | 'source'>,
): boolean {
  if (file.type !== 'application/pdf') {
    return false;
  }
  if (file.llmDeliveryPath === 'text' || file.llmDeliveryPath === 'none') {
    return false;
  }
  if ((file.source ?? FileSources.local) === FileSources.text) {
    return false;
  }
  return true;
}

async function extractPdfTextFromBuffer(
  buffer: Buffer,
  filename: string,
  req?: Pick<ServerRequest, 'config'>,
): Promise<string> {
  const tmpDir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'lc-oversized-pdf-'));
  const safeName = (filename || 'document.pdf').replace(/[^\w.\-()+ ]+/g, '_');
  const tmpPath = path.join(tmpDir, safeName.endsWith('.pdf') ? safeName : `${safeName}.pdf`);
  try {
    await fs.promises.writeFile(tmpPath, buffer);
    const result = await parseDocument({
      file: {
        path: tmpPath,
        originalname: filename || 'document.pdf',
        mimetype: 'application/pdf',
        size: buffer.length,
      } as Express.Multer.File,
      req,
    });
    return typeof result.text === 'string' ? result.text : '';
  } finally {
    await fs.promises.rm(tmpDir, { recursive: true, force: true }).catch(() => undefined);
  }
}

/**
 * Mutates an oversized provider-bound PDF into a text-delivery attachment (in memory for this turn).
 * Reuses already-extracted `file.text` when present; otherwise extracts via the document parser.
 */
export async function divertOversizedPdfAttachment(
  file: IMongoFile & { text?: string },
  params: {
    req: ServerRequest;
    getStrategyFunctions: (source: string) => StrategyFunctions;
  },
): Promise<void> {
  if (!isProviderBoundPdf(file) || !exceedsProviderPdfLimit(file.bytes)) {
    return;
  }

  const fileId = file.file_id || file.temp_file_id || file.filename || 'unknown';
  const existing = oversizedPdfInFlight.get(fileId);
  if (existing) {
    await existing;
    return;
  }

  const work = (async () => {
    const bytes = file.bytes ?? 0;
    const note = formatOversizedPdfNote(file.filename || 'document.pdf', bytes);
    let extracted = typeof file.text === 'string' ? file.text.trim() : '';

    if (!extracted) {
      const encodingMethods: Record<string, StrategyFunctions> = {};
      const processed = await getFileStream(
        params.req,
        file,
        encodingMethods,
        params.getStrategyFunctions,
        configuredRequestBudget(params.req.config, 'fileFetchMs'),
      );
      if (!processed?.content) {
        throw new OversizedPdfEmptyTextError(file.filename || 'document.pdf');
      }
      const buffer = Buffer.from(processed.content, 'base64');
      try {
        extracted = (await extractPdfTextFromBuffer(buffer, file.filename || 'document.pdf', params.req)).trim();
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        if (/no text found/i.test(message) || !message.trim()) {
          throw new OversizedPdfEmptyTextError(file.filename || 'document.pdf');
        }
        logger.warn(
          `[oversizedPdf] Extraction failed for ${file.filename || fileId}: ${message}`,
        );
        throw new OversizedPdfEmptyTextError(file.filename || 'document.pdf');
      }
    }

    if (!extracted) {
      throw new OversizedPdfEmptyTextError(file.filename || 'document.pdf');
    }

    file.text = `${note}\n\n${extracted}`;
    file.llmDeliveryPath = 'text';
    file.metadata = {
      ...(file.metadata ?? {}),
      oversizedPdfTextFallback: true,
    };
  })();

  oversizedPdfInFlight.set(fileId, work);
  try {
    await work;
  } finally {
    if (oversizedPdfInFlight.get(fileId) === work) {
      oversizedPdfInFlight.delete(fileId);
    }
  }
}

/**
 * Divert every oversized PDF in the list to text delivery for this turn.
 * Safe to call from parallel context/document paths: in-flight work is deduped per file id.
 */
export async function divertOversizedPdfAttachments(
  files: Array<IMongoFile & { text?: string }> | null | undefined,
  params: {
    req: ServerRequest;
    getStrategyFunctions: (source: string) => StrategyFunctions;
  },
): Promise<void> {
  if (!files?.length) {
    return;
  }
  await Promise.all(files.map((file) => divertOversizedPdfAttachment(file, params)));
}

/** Test helper — clears the in-flight map between cases. */
export function __resetOversizedPdfInFlightForTests(): void {
  oversizedPdfInFlight.clear();
}
