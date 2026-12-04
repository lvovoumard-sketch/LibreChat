import { Suspense } from 'react';
import { Spinner } from '@librechat/client';
import type { DocumentBlobState } from './useDocumentBlob';
import UnavailableViewer from './viewers/UnavailableViewer';
import MarkdownViewer from './viewers/MarkdownViewer';
import { lazyWithRecovery } from '~/lib/assets/lazy';
import EmbedViewer from './viewers/EmbedViewer';
import ImageViewer from './viewers/ImageViewer';
import TextViewer from './viewers/TextViewer';
import CsvViewer from './viewers/CsvViewer';
import { useLocalize } from '~/hooks';

const PdfViewer = lazyWithRecovery(() => import('./viewers/PdfViewer'));
const XlsxViewer = lazyWithRecovery(() => import('./viewers/XlsxViewer'));
const DocxViewer = lazyWithRecovery(() => import('./viewers/DocxViewer'));

function ViewerFallback({ converting = false }: { converting?: boolean }) {
  const localize = useLocalize();
  return (
    <div className="flex h-full flex-col items-center justify-center gap-3 px-4 text-center">
      <Spinner className="size-8" />
      {converting ? (
        <p className="text-text-secondary text-sm">{localize('com_ui_doc_preview_converting')}</p>
      ) : null}
    </div>
  );
}

export default function ViewerRouter({
  state,
  filename,
}: {
  state: DocumentBlobState;
  filename: string;
}) {
  if (state.tooLarge) {
    return <UnavailableViewer reason="tooLarge" />;
  }
  if (state.error || state.kind === false) {
    return (
      <UnavailableViewer
        reason={state.kind === false ? 'unsupported' : 'error'}
        errorCode={state.errorCode}
        errorDetail={state.errorDetail}
      />
    );
  }
  if (state.loading) {
    return <ViewerFallback converting={state.converting} />;
  }

  switch (state.kind) {
    case 'officeEmbed':
      return state.embedUrl ? (
        <EmbedViewer url={state.embedUrl} title={filename} />
      ) : (
        <UnavailableViewer reason="error" />
      );
    case 'image':
      return state.objectUrl ? (
        <ImageViewer url={state.objectUrl} alt={filename} />
      ) : (
        <UnavailableViewer reason="error" />
      );
    case 'text':
      return <TextViewer text={state.text ?? ''} />;
    case 'markdown':
      return <MarkdownViewer text={state.text ?? ''} />;
    case 'csv':
      return <CsvViewer text={state.text ?? ''} />;
    case 'pdf':
    case 'convertedPdf':
      return state.blob ? (
        <Suspense fallback={<ViewerFallback />}>
          <PdfViewer blob={state.blob} />
        </Suspense>
      ) : (
        <UnavailableViewer reason="error" />
      );
    case 'xlsx':
      return state.blob ? (
        <Suspense fallback={<ViewerFallback />}>
          <XlsxViewer blob={state.blob} />
        </Suspense>
      ) : (
        <UnavailableViewer reason="error" />
      );
    case 'docx':
      return state.blob ? (
        <Suspense fallback={<ViewerFallback />}>
          <DocxViewer blob={state.blob} />
        </Suspense>
      ) : (
        <UnavailableViewer reason="error" />
      );
    default:
      return <UnavailableViewer />;
  }
}
