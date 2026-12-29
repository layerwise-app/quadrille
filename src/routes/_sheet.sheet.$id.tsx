import { createFileRoute } from '@tanstack/react-router';
import { config } from '~/quadrille.config';
import { seo } from '~/utils/seo';

/** A workbook in this browser, or an empty one at /sheet/new. */
export const Route = createFileRoute('/_sheet/sheet/$id')({
  head: () => seo({ title: `Workbook — ${config.name}`, noindex: true }),
  component: () => null
});
