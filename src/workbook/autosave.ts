export type SaveState = 'saved' | 'waiting' | 'saving' | 'offline' | 'failed';

type Options = {
  /** Milliseconds after the last change */
  idle: number;
  /** Longest wait during steady work */
  atMost: number;
  /** Saves the newest state; `false` means it couldn't be reached */
  save: () => Promise<'saved' | 'offline' | 'failed'>;
  onState: (state: SaveState) => void;
};

/**
 * Saves a moment after the last change, and now and then during steady work.
 * 1 save runs at a time; changes made meanwhile are saved right after it.
 */
export function createAutosave({ idle, atMost, save, onState }: Options) {
  let timer: ReturnType<typeof setTimeout> | undefined;
  let firstChange = 0;
  let running: Promise<void> | null = null;
  let dirty = false;
  let stopped = false;

  const schedule = (delay: number) => {
    clearTimeout(timer);
    timer = setTimeout(() => void run(), delay);
  };

  const run = async (): Promise<void> => {
    if (running) return running;
    if (!dirty || stopped) return;
    clearTimeout(timer);
    dirty = false;
    firstChange = 0;
    onState('saving');
    running = save()
      .catch(() => 'failed' as const)
      .then((result) => {
        running = null;
        if (result !== 'saved') {
          dirty = true;
          onState(result);
          if (!stopped) schedule(result === 'offline' ? 5000 : 15_000);
        } else if (dirty) {
          onState('waiting');
          if (!stopped) schedule(idle);
        } else onState('saved');
      });
    return running;
  };

  return {
    /** Something changed. */
    touch() {
      const now = Date.now();
      if (!dirty) onState('waiting');
      dirty = true;
      firstChange ||= now;
      schedule(Math.max(0, Math.min(idle, firstChange + atMost - now)));
    },
    /** Saves now and waits until everything is saved. */
    async flush() {
      if (running) await running;
      await run();
    },
    isDirty: () => dirty || running !== null,
    /** Stops timers; `flush` first to keep the last changes. */
    stop() {
      stopped = true;
      clearTimeout(timer);
    }
  };
}
