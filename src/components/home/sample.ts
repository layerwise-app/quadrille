import { useQuery } from '@tanstack/react-query';
import { useEffect, useRef, useState } from 'react';
import { samples } from '~/samples';

/** The sample the home page works with; it's the one with a chart. */
export const shown = samples.find((s) => s.id === 'season-budget') ?? samples[0]!;

/** Reads the sample the same way as a dropped file, once it's near. */
export function useSample(near: boolean) {
  return useQuery({
    queryKey: ['home-sample', shown.file],
    enabled: near,
    staleTime: Infinity,
    queryFn: async () => {
      const [{ openFile }, response] = await Promise.all([
        import('~/files/client'),
        fetch(`/samples/${shown.file}`)
      ]);
      if (!response.ok) throw new Error(`Sample: ${response.status}`);
      const bytes = new Uint8Array(await response.arrayBuffer());
      return { bytes, opened: await openFile(bytes, shown.file) };
    }
  });
}

/** True once an element is about to scroll into view. */
export function useNear<T extends Element>() {
  const ref = useRef<T>(null);
  const [near, setNear] = useState(false);
  useEffect(() => {
    if (!ref.current) return;
    const watch = new IntersectionObserver(
      ([entry]) => {
        if (!entry?.isIntersecting) return;
        setNear(true);
        watch.disconnect();
      },
      { rootMargin: '600px' }
    );
    watch.observe(ref.current);
    return () => watch.disconnect();
  }, []);
  return [ref, near] as const;
}
