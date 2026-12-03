import { Suspense, lazy } from 'react';
import { Spinner } from '@librechat/client';

const MarkdownLite = lazy(() => import('~/components/Chat/Messages/Content/MarkdownLite'));

export default function MarkdownViewer({ text }: { text: string }) {
  return (
    <div className="text-text-primary h-full overflow-auto p-4 text-sm">
      <Suspense
        fallback={
          <div className="flex h-32 items-center justify-center">
            <Spinner className="size-6" />
          </div>
        }
      >
        <MarkdownLite content={text} />
      </Suspense>
    </div>
  );
}
