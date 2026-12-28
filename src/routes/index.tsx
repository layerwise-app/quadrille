import { samples } from '~/samples';
import { createFileRoute } from '@tanstack/react-router';
import { Button } from '~/components/ui/button';
import { useFilePicker, useOpening } from '~/files/opening';
import { useNewWorkbook } from '~/files/new-workbook';

export const Route = createFileRoute('/')({ component: Home });
function Home() {
  const pick = useFilePicker();
  const create = useNewWorkbook();
  const { openSample } = useOpening();
  return (
    <main className='p-10'>
      <Button onClick={pick}>Open a file</Button>
      <Button onClick={create}>New workbook</Button>
    {samples.map((x)=><button key={x.id} onClick={()=>openSample(x.id)}>{x.name}</button>)}</main>
  );
}
