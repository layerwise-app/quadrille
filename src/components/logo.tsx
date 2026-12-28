/**
 * Quadrille's mark: a selected cell with its fill handle, which makes a Q.
 * The same drawing is in public/logo.svg.
 */
export function Logo({ className }: { className?: string }) {
  return (
    <svg viewBox='0 0 1024 1024' className={className} aria-hidden>
      <rect width='1024' height='1024' rx='96' fill='#232c5e' />
      <path
        d='M256 0V1024M672 0V1024M0 256H1024M0 672H1024'
        stroke='#5a67b4'
        strokeWidth='16'
      />
      <path
        d='M256 256H672V672H256Z'
        fill='#232c5e'
        stroke='#fbfcff'
        strokeWidth='128'
      />
      <path d='M576 576H864V864H576Z' fill='#232c5e' />
      <path d='M624 624H832V832H624Z' fill='#e2596a' />
    </svg>
  );
}
