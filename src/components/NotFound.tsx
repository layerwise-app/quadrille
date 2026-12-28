import { useNavigate } from '@tanstack/react-router';
import { MissingWorkbook } from './sheet-states';

export function NotFound() {
  const navigate = useNavigate();
  return (
    <MissingWorkbook
      title='Nothing on this page'
      message='The address may have a typo, or what was here was moved or removed.'
      action='Go to the front page'
      onHome={() => void navigate({ to: '/' })}
    />
  );
}
