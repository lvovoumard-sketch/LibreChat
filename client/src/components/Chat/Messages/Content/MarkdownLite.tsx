import { memo, useMemo } from 'react';
import remarkGfm from 'remark-gfm';
import remarkMath from 'remark-math';
import supersub from 'remark-supersub';
import ReactMarkdown from 'react-markdown';
import { protectSharePointMarkdownLinks } from 'librechat-data-provider';
import type { PluggableList } from 'unified';
import {
  code,
  codeNoExecution,
  a,
  p,
  img,
  table,
  ul,
  ol,
  h1,
  h2,
  h3,
  h4,
  h5,
  h6,
  blockquote,
} from './MarkdownComponents';
import { CodeBlockProvider, ArtifactProvider } from '~/Providers';
import { toRehypePlugins, useRehypeModules } from './rehype';
import MarkdownErrorBoundary from './MarkdownErrorBoundary';
import { remarkApproxTilde } from '~/utils';

const MarkdownLite = memo(
  ({ content = '', codeExecution = true }: { content?: string; codeExecution?: boolean }) => {
    const rendered = useMemo(() => protectSharePointMarkdownLinks(content), [content]);
    const rehypePlugins: PluggableList = toRehypePlugins(useRehypeModules(content));

    return (
      <MarkdownErrorBoundary content={rendered} codeExecution={codeExecution}>
        <ArtifactProvider>
          <CodeBlockProvider>
            <ReactMarkdown
              remarkPlugins={[
                remarkApproxTilde,
                /** @ts-ignore */
                supersub,
                remarkGfm,
                [remarkMath, { singleDollarTextMath: false }],
              ]}
              /** @ts-ignore */
              rehypePlugins={rehypePlugins}
              components={
                {
                  code: codeExecution ? code : codeNoExecution,
                  a,
                  p,
                  img,
                  table,
                  ul,
                  ol,
                  h1,
                  h2,
                  h3,
                  h4,
                  h5,
                  h6,
                  blockquote,
                } as {
                  [nodeType: string]: React.ElementType;
                }
              }
            >
              {rendered}
            </ReactMarkdown>
          </CodeBlockProvider>
        </ArtifactProvider>
      </MarkdownErrorBoundary>
    );
  },
);

export default MarkdownLite;
