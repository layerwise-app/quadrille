import { useId, type ReactNode } from 'react';
import { config } from '~/quadrille.config';

/**
 * Quadrille paper that's there before any script runs. The squares line up
 * with the ones a file opens on, so opening starts without a jump.
 */
export function PaperPattern({ className }: { className?: string }) {
  const id = useId();
  const every = 20 * config.strongLineEvery;
  return (
    <svg aria-hidden className={className}>
      <defs>
        <pattern
          id={id}
          x='6'
          y='68'
          width='20'
          height={every}
          patternUnits='userSpaceOnUse'
        >
          {Array.from({ length: config.strongLineEvery }, (_, i) => (
            <rect
              key={i}
              y={i * 20}
              width='20'
              height='1'
              fill={i ? 'var(--line)' : 'var(--line-strong)'}
            />
          ))}
          <rect width='1' height={every} fill='var(--line)' />
        </pattern>
      </defs>
      <rect width='100%' height='100%' fill={`url(#${id})`} />
    </svg>
  );
}

/** 1 part of the page: its name left of the margin line, the rest right. */
export function Entry({
  id,
  title,
  about,
  children
}: {
  id: string;
  title: string;
  about: ReactNode;
  children: ReactNode;
}) {
  return (
    <section
      aria-labelledby={id}
      className='relative border-t border-line-strong py-12 pr-4 pl-4 md:py-16 md:pr-8 md:pl-10'
    >
      <h2
        id={id}
        className='text-sm font-semibold md:absolute md:top-[4.4rem] md:right-full md:w-(--gutter) md:pr-5 md:pl-4'
      >
        {title}
      </h2>
      <div className='max-w-[62ch] text-[17px] leading-7 text-pretty max-md:mt-2'>
        {about}
      </div>
      <div className='mt-8 max-w-[960px]'>{children}</div>
    </section>
  );
}
