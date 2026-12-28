import { useSyncExternalStore } from 'react';
import { ChartDrawing } from '~/components/chart-drawing';
import type { EditorSession } from './session';

/** A chart from the file, drawn in its place. It can't be edited here. */
export function ChartPicture(session: EditorSession) {
  return function Picture({ data }: { data?: { chartId?: string } }) {
    useSyncExternalStore(session.charts.subscribe, session.charts.version);
    const id = data?.chartId ?? '';
    const chart = session.charts.find(id);
    return chart ? (
      <ChartDrawing chart={chart} series={session.charts.series(id)} />
    ) : null;
  };
}
