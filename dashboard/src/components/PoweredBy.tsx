export const PORTFOLIO = "https://nobie.netlify.app";

export function PoweredBy({ className = "" }: { className?: string }) {
  return (
    <p className={`powered ${className}`}>
      Powered by <a href={PORTFOLIO} target="_blank" rel="noopener noreferrer">Noby Tebulo</a>
    </p>
  );
}
