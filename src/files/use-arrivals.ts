import { useEffect, useState } from 'react';
import type { ArrivalState } from './arrivals';

/**
 * Workbooks this person is adding to workspaces from this browser. Also goes
 * on with uploads that a closed page left behind.
 */
export function useArrivals(userId: string): ArrivalState[] {
  const [list, setList] = useState<ArrivalState[]>([]);
  useEffect(() => {
    let stop = () => {};
    let gone = false;
    void import('./arrivals').then((m) => {
      if (gone) return;
      const read = () => setList(m.arrivals().filter((a) => a.userId === userId));
      stop = m.subscribeArrivals(read);
      read();
      return m.resumeArrivals(userId);
    }).catch(console.error);
    return () => {
      gone = true;
      stop();
    };
  }, [userId]);
  return list;
}
