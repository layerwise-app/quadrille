import { createFileRoute } from '@tanstack/react-router';
import { Button } from '~/components/ui/button';
import { useFilePicker } from '~/files/opening';
import { useNewWorkbook } from '~/files/new-workbook';

export const Route = createFileRoute('/')({ component: Home });
function Home() {
  const pick = useFilePicker();
  const create = useNewWorkbook();
  return (
    <main className='p-10'>
      <Button onClick={pick}>Open a file</Button>
      <Button onClick={create}>New workbook</Button>
    </main>
  );
}
