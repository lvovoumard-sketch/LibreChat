import { Suspense } from 'react';
import { Spinner } from '@librechat/client';
import { lazyWithRecovery } from '~/lib/assets/lazy';
import type { DocumentBlobState } from './useDocumentBlob';
import ImageViewer from './viewers/ImageViewer';
import TextViewer from './viewers/TextViewer';
import MarkdownViewer from './viewers/MarkdownViewer';
import CsvViewer from './viewers/CsvViewer';
import UnavailableViewer from './viewers/UnavailableViewer';

const PdfViewer = lazyWithRecovery(() => import('./viewers/PdfViewer'));
const XlsxViewer = lazyWithRecovery(() => import('./viewers/XlsxViewer'));
const DocxViewer = lazyWithRecovery(() => import('./viewers/DocxViewer'));

function ViewerFallback() {
  return (
    <div className="flex h-full items-center justify-center">
      <Spinner className="size-8" />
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
    return <UnavailableViewer reason={state.kind === false ? 'unsupported' : 'error'} />;
  }
  if (state.loading) {
    return <ViewerFallback />;
  }

  switch (state.kind) {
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
    case 'pptx':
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
