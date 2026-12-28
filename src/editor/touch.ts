/** How far a finger may slip and still be tapping, in pixels */
const SLIP = 8;
/** What's left of the speed after each millisecond of coasting */
const FRICTION = 0.997;

type Finger = {
  id: number;
  target: HTMLCanvasElement;
  startX: number;
  startY: number;
  x: number;
  y: number;
  time: number;
  speedX: number;
  speedY: number;
  moved: boolean;
};

/**
 * Makes a finger scroll the grid instead of selecting cells. The grid sees
 * wheel turns for drags, and mouse clicks for taps.
 */
export function scrollByTouch(
  host: HTMLElement,
  options: { selected: () => string; edit: () => void }
): () => void {
  let finger: Finger | null = null;
  let frame = 0;
  let mimicking = false;
  let lastTap = '';

  const scroll = (target: HTMLCanvasElement, x: number, y: number) => {
    const { left, top, width, height } = target.getBoundingClientRect();
    target.dispatchEvent(
      new WheelEvent('wheel', {
        deltaX: x,
        deltaY: y,
        clientX: left + width / 2,
        clientY: top + height / 2,
        bubbles: true,
        cancelable: true
      })
    );
  };

  const coast = ({ target, speedX, speedY }: Finger) => {
    let before = performance.now();
    const step = (now: number) => {
      const passed = Math.min(40, now - before);
      before = now;
      speedX *= FRICTION ** passed;
      speedY *= FRICTION ** passed;
      if (Math.hypot(speedX, speedY) < 0.03) return;
      scroll(target, speedX * passed, speedY * passed);
      frame = requestAnimationFrame(step);
    };
    frame = requestAnimationFrame(step);
  };

  const tap = ({ target, x, y }: Finger) => {
    const before = options.selected();
    mimicking = true;
    for (const type of ['pointerdown', 'pointerup'] as const)
      target.dispatchEvent(
        new PointerEvent(type, {
          pointerId: 1,
          pointerType: 'mouse',
          isPrimary: true,
          button: 0,
          buttons: type === 'pointerdown' ? 1 : 0,
          clientX: x,
          clientY: y,
          bubbles: true,
          cancelable: true
        })
      );
    mimicking = false;
    const now = options.selected();
    // The first tap picks the cell and the second one edits it.
    if (now && now === before && now === lastTap) options.edit();
    lastTap = now;
  };

  const onPointer = (event: PointerEvent) => {
    if (mimicking || event.pointerType !== 'touch') return;
    const { target } = event;
    if (!(target instanceof HTMLCanvasElement) && !finger) return;
    event.stopPropagation();
    if (event.type === 'pointerdown') {
      cancelAnimationFrame(frame);
      if (finger || !(target instanceof HTMLCanvasElement)) return;
      finger = {
        id: event.pointerId,
        target,
        startX: event.clientX,
        startY: event.clientY,
        x: event.clientX,
        y: event.clientY,
        time: event.timeStamp,
        speedX: 0,
        speedY: 0,
        moved: false
      };
      target.setPointerCapture?.(event.pointerId);
      return;
    }
    if (!finger || finger.id !== event.pointerId) return;
    if (event.type === 'pointermove') {
      finger.moved ||=
        Math.hypot(event.clientX - finger.startX, event.clientY - finger.startY) >
        SLIP;
      if (!finger.moved) return;
      const x = finger.x - event.clientX;
      const y = finger.y - event.clientY;
      const passed = Math.max(1, event.timeStamp - finger.time);
      finger.speedX = finger.speedX * 0.4 + (x / passed) * 0.6;
      finger.speedY = finger.speedY * 0.4 + (y / passed) * 0.6;
      Object.assign(finger, {
        x: event.clientX,
        y: event.clientY,
        time: event.timeStamp
      });
      scroll(finger.target, x, y);
      return;
    }
    const last = finger;
    finger = null;
    if (event.type !== 'pointerup') return;
    if (!last.moved) tap(last);
    else if (
      event.timeStamp - last.time < 60 &&
      !window.matchMedia('(prefers-reduced-motion: reduce)').matches
    )
      coast(last);
  };

  const types = ['pointerdown', 'pointermove', 'pointerup', 'pointercancel'] as const;
  for (const type of types) host.addEventListener(type, onPointer, true);
  return () => {
    cancelAnimationFrame(frame);
    for (const type of types) host.removeEventListener(type, onPointer, true);
  };
}
