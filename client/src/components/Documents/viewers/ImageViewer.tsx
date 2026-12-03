export default function ImageViewer({ url, alt }: { url: string; alt: string }) {
  return (
    <div className="flex h-full w-full items-center justify-center overflow-auto p-4">
      <img src={url} alt={alt} className="max-h-full max-w-full object-contain" />
    </div>
  );
}
