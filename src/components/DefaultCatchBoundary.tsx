import { useRouter, type ErrorComponentProps } from '@tanstack/react-router';
import { useEffect } from 'react';
import { MissingWorkbook } from './sheet-states';

export function DefaultCatchBoundary({ error }: ErrorComponentProps) {
  const router = useRouter();
  useEffect(() => console.error(error), [error]);
  return (
    <MissingWorkbook
      title='This page didn’t load'
      message='Something went wrong on the way. Your saved work isn’t affected.'
      action='Try again'
      onHome={() => void router.invalidate()}
    />
  );
}
