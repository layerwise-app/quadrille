/** The Layerwise badge, for light and dark paper. */
export function PoweredBy() {
  return (
    <a
      href='https://layerwise.app'
      target='_blank'
      rel='noopener'
      className='inline-block rounded-[3px]'
    >
      <img
        src='https://layerwise.app/powered-by.png'
        alt='Powered by Layerwise'
        width={174}
        height={28}
        loading='lazy'
        className='dark:hidden'
      />
      <img
        src='https://layerwise.app/powered-by-dark.png'
        alt='Powered by Layerwise'
        width={174}
        height={28}
        loading='lazy'
        className='hidden dark:block'
      />
    </a>
  );
}
