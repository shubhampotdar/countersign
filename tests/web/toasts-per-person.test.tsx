// @vitest-environment jsdom
/**
 * Toasts belong to the person they were said to: when someone else starts using the app, what was
 * said to the last person goes, and the page underneath is not drawn afresh (its focus stays).
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { describe, expect, it } from 'vitest';
import { ToastProvider, useToast } from '../../src/web/toast';

function Say(): ReactElement {
  const toast = useToast();
  return (
    <button type="button" onClick={() => toast('error', 'Ada’s comment was refused.')}>
      Say
    </button>
  );
}

function Shared(): ReactElement {
  const [owner, setOwner] = useState('ada');
  return (
    <ToastProvider owner={owner}>
      <Say />
      <input aria-label="Kept" />
      <button type="button" onClick={() => setOwner('priya')}>
        Priya now
      </button>
    </ToastProvider>
  );
}

describe('toasts when the person changes', () => {
  it('drops what was said to the last person, keeping the page as it is', async () => {
    render(<Shared />);
    fireEvent.click(screen.getByRole('button', { name: 'Say' }));
    expect(screen.getByText('Ada’s comment was refused.')).toBeTruthy();
    const input = screen.getByLabelText('Kept') as HTMLInputElement;
    fireEvent.change(input, { target: { value: 'typed' } });
    fireEvent.click(screen.getByRole('button', { name: 'Priya now' }));
    await waitFor(() => expect(screen.queryByText('Ada’s comment was refused.')).toBeNull());
    // the same element, not drawn afresh
    expect(screen.getByLabelText('Kept')).toBe(input);
    expect(input.value).toBe('typed');
  });
});
