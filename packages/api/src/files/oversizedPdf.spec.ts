/**
 * @jest-environment node
 */

jest.mock('@librechat/data-schemas', () => ({
  logger: { error: jest.fn(), debug: jest.fn(), warn: jest.fn(), info: jest.fn() },
}));

jest.mock('~/files/documents/crud', () => ({
  parseDocument: jest.fn(),
}));

jest.mock('~/files/encode/utils', () => ({
  getFileStream: jest.fn(),
}));

jest.mock('~/utils/timeouts', () => ({
  configuredRequestBudget: jest.fn(() => undefined),
}));

import { mbToBytes } from 'librechat-data-provider';
import { parseDocument } from '~/files/documents/crud';
import { getFileStream } from '~/files/encode/utils';
import {
  DEFAULT_PROVIDER_PDF_MAX_MB,
  PROVIDER_PDF_BASE64_SAFETY,
  __resetOversizedPdfInFlightForTests,
  divertOversizedPdfAttachment,
  exceedsProviderPdfLimit,
  formatOversizedPdfNote,
  getProviderPdfMaxMb,
  OversizedPdfEmptyTextError,
} from './oversizedPdf';

describe('oversizedPdf', () => {
  const ORIGINAL_ENV = { ...process.env };

  beforeEach(() => {
    jest.clearAllMocks();
    __resetOversizedPdfInFlightForTests();
    process.env = { ...ORIGINAL_ENV };
    delete process.env.PROVIDER_PDF_MAX_MB;
  });

  afterAll(() => {
    process.env = ORIGINAL_ENV;
  });

  describe('getProviderPdfMaxMb / exceedsProviderPdfLimit', () => {
    it('defaults to 10 MB', () => {
      expect(getProviderPdfMaxMb()).toBe(DEFAULT_PROVIDER_PDF_MAX_MB);
    });

    it('reads PROVIDER_PDF_MAX_MB from the environment', () => {
      process.env.PROVIDER_PDF_MAX_MB = '8';
      expect(getProviderPdfMaxMb()).toBe(8);
    });

    it('keeps PDFs under the threshold on the provider path', () => {
      const under = Math.floor(mbToBytes(10) * PROVIDER_PDF_BASE64_SAFETY) - 1;
      expect(exceedsProviderPdfLimit(under)).toBe(false);
    });

    it('flags PDFs above the threshold (with base64 safety margin)', () => {
      const over = Math.floor(mbToBytes(10) * PROVIDER_PDF_BASE64_SAFETY) + 1;
      expect(exceedsProviderPdfLimit(over)).toBe(true);
      expect(exceedsProviderPdfLimit(mbToBytes(11))).toBe(true);
    });
  });

  describe('formatOversizedPdfNote', () => {
    it('includes filename and rounded size', () => {
      expect(formatOversizedPdfNote('rapport.pdf', mbToBytes(11))).toBe(
        '[Fichier volumineux : rapport.pdf (11 Mo) — seul le texte est analysé, pas les images]',
      );
    });
  });

  describe('divertOversizedPdfAttachment', () => {
    const req = { config: {} } as never;
    const getStrategyFunctions = jest.fn();

    it('does not alter PDFs under the threshold', async () => {
      const file = {
        file_id: 'small',
        filename: 'small.pdf',
        type: 'application/pdf',
        bytes: mbToBytes(2),
        llmDeliveryPath: 'provider' as const,
      };

      await divertOversizedPdfAttachment(file, { req, getStrategyFunctions });

      expect(file.llmDeliveryPath).toBe('provider');
      expect(file.text).toBeUndefined();
      expect(getFileStream).not.toHaveBeenCalled();
    });

    it('reuses existing extracted text for oversized PDFs', async () => {
      const file = {
        file_id: 'large-with-text',
        filename: 'big.pdf',
        type: 'application/pdf',
        bytes: mbToBytes(11),
        llmDeliveryPath: 'provider' as const,
        text: 'Contenu déjà extrait',
      };

      await divertOversizedPdfAttachment(file, { req, getStrategyFunctions });

      expect(file.llmDeliveryPath).toBe('text');
      expect(file.text).toContain('[Fichier volumineux : big.pdf (11 Mo)');
      expect(file.text).toContain('Contenu déjà extrait');
      expect(getFileStream).not.toHaveBeenCalled();
    });

    it('extracts text for oversized PDFs without stored text', async () => {
      (getFileStream as jest.Mock).mockResolvedValue({
        content: Buffer.from('%PDF-fake').toString('base64'),
        file: {},
        metadata: {},
      });
      (parseDocument as jest.Mock).mockResolvedValue({
        text: 'Texte extrait du PDF',
        filename: 'big.pdf',
        bytes: 20,
        filepath: 'document_parser',
        images: [],
      });

      const file = {
        file_id: 'large-no-text',
        filename: 'big.pdf',
        type: 'application/pdf',
        bytes: mbToBytes(11),
        llmDeliveryPath: 'provider' as const,
        filepath: '/files/big.pdf',
      };

      await divertOversizedPdfAttachment(file, { req, getStrategyFunctions });

      expect(file.llmDeliveryPath).toBe('text');
      expect(file.text).toContain('Texte extrait du PDF');
      expect(file.metadata?.oversizedPdfTextFallback).toBe(true);
      expect(parseDocument).toHaveBeenCalled();
    });

    it('throws a clear error when an oversized PDF has no extractable text', async () => {
      (getFileStream as jest.Mock).mockResolvedValue({
        content: Buffer.from('%PDF-scanned').toString('base64'),
        file: {},
        metadata: {},
      });
      (parseDocument as jest.Mock).mockRejectedValue(new Error('No text found in document'));

      const file = {
        file_id: 'scanned',
        filename: 'scan.pdf',
        type: 'application/pdf',
        bytes: mbToBytes(12),
        llmDeliveryPath: 'provider' as const,
        filepath: '/files/scan.pdf',
      };

      await expect(divertOversizedPdfAttachment(file, { req, getStrategyFunctions })).rejects.toBeInstanceOf(
        OversizedPdfEmptyTextError,
      );
      await expect(divertOversizedPdfAttachment(file, { req, getStrategyFunctions })).rejects.toThrow(
        /ne contient pas de texte extractible/,
      );
    });

    it('leaves non-PDF files unchanged', async () => {
      const file = {
        file_id: 'docx',
        filename: 'notes.docx',
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        bytes: mbToBytes(20),
        llmDeliveryPath: 'provider' as const,
      };

      await divertOversizedPdfAttachment(file, { req, getStrategyFunctions });
      expect(file.llmDeliveryPath).toBe('provider');
      expect(getFileStream).not.toHaveBeenCalled();
    });
  });
});
