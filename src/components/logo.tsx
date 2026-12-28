/** Quadrille's mark: a square of ruled paper with its margin and 1 filled cell. */
export function Logo({ className }: { className?: string }) {
  return (
    <svg viewBox='0 0 32 32' className={className} aria-hidden>
      <rect width='32' height='32' rx='3' fill='#232c5e' />
      <path d='M9 0V32' stroke='#e2596a' strokeWidth='2.5' />
      <path d='M9 11H32M9 21H32M20 0V32' stroke='#8d98dc' strokeWidth='1.25' />
      <rect x='20.6' y='11.6' width='11.4' height='8.8' fill='#fbfcff' />
    </svg>
  );
}
