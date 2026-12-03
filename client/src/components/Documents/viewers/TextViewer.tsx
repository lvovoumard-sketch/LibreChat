export default function TextViewer({ text }: { text: string }) {
  return (
    <pre className="text-text-primary h-full overflow-auto p-4 font-mono text-sm break-words whitespace-pre-wrap">
      {text}
    </pre>
  );
}
