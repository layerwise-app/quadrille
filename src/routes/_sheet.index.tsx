import { createFileRoute, redirect } from '@tanstack/react-router';
import { getAuthSession } from '~/lib/auth.functions';
import { site, siteUrl } from '~/lib/site';
import { config } from '~/quadrille.config';
import { seo } from '~/utils/seo';

/** The workbook used last or an empty one; members get their list. */
export const Route = createFileRoute('/_sheet/')({
  beforeLoad: async () => {
    if (!config.features.accounts) return;
    const session = await getAuthSession().catch(() => null);
    if (session) throw redirect({ to: '/dashboard' });
  },
  head: () =>
    seo({
      title: `${config.name}: edit Excel files online and get them back intact`,
      description: site.description,
      path: '/',
      jsonLd: {
        '@context': 'https://schema.org',
        '@type': 'WebApplication',
        name: config.name,
        url: siteUrl('/'),
        description: site.description,
        applicationCategory: 'BusinessApplication',
        operatingSystem: 'Any',
        browserRequirements: 'Needs a current browser with JavaScript',
        featureList: [
          'Open, edit, and download .xlsx files',
          'Keep charts, pivot tables, and print settings in the file',
          'Approval stamps on ranges',
          'Shared workspaces with versions'
        ]
      }
    }),
  component: () => null
});
