import { OrientationToggle } from '@features/orientation-toggle';

export function TaskPane(): JSX.Element {
  return (
    <main style={{ padding: '20px', fontFamily: 'Segoe UI, sans-serif' }}>
      <h1>FactorialRow</h1>
      <p>
        Use <code>=TESTVELIXO.FACTORIALROW(N)</code> to generate a spill range
        of factorials from 0! to N!.
      </p>
      <OrientationToggle />
    </main>
  );
}
