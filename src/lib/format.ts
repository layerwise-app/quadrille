const day = new Intl.DateTimeFormat('en-US', {
  month: 'long',
  day: 'numeric',
  year: 'numeric'
});
const short = new Intl.DateTimeFormat('en-US', {
  month: 'short',
  day: 'numeric',
  year: 'numeric'
});
const time = new Intl.DateTimeFormat('en-US', {
  hour: 'numeric',
  minute: '2-digit'
});

type When = Date | number;

/** May 14, 2026 */
export const longDate = (when: When) => day.format(when);
export const shortDate = (when: When) => short.format(when);
/** May 14, 2026, 3:20 PM */
export const dateTime = (when: When) => `${day.format(when)}, ${time.format(when)}`;

/** Today with a time, and other days with a date */
export function recent(when: When, now = Date.now()): string {
  const date = new Date(when);
  const seconds = (now - date.getTime()) / 1000;
  if (seconds < 60) return 'Just now';
  if (seconds < 3600) {
    const minutes = Math.floor(seconds / 60);
    return `${minutes} ${minutes === 1 ? 'minute' : 'minutes'} ago`;
  }
  return new Date(now).toDateString() === date.toDateString()
    ? `Today, ${time.format(date)}`
    : short.format(date);
}

export const count = (n: number, one: string, many = `${one}s`) =>
  `${n.toLocaleString('en-US')} ${n === 1 ? one : many}`;

export function fileSize(bytes: number): string {
  if (bytes < 1000) return `${bytes} bytes`;
  if (bytes < 1_000_000) return `${Math.round(bytes / 1000)} KB`;
  return `${(bytes / 1_000_000).toFixed(1)} MB`;
}
