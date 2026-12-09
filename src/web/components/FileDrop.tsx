/**
 * The dashed "drop a file here, or click to choose" box. The box is a button
 * that opens the file picker; the file input itself stays hidden beside it,
 * since an input may not sit inside a button.
 */
import { useRef, useState, type DragEvent, type ReactElement, type ReactNode } from 'react';

export function FileDrop({
  accept,
  multiple,
  acceptsDrop = true,
  className = '',
  inputTestId,
  onFiles,
  children,
}: {
  /** file extensions the picker offers, e.g. ".xlsx" */
  accept: string;
  multiple?: boolean;
  /** false for a box that only opens the picker */
  acceptsDrop?: boolean;
  className?: string;
  inputTestId?: string;
  onFiles: (files: FileList) => void;
  children: ReactNode;
}): ReactElement {
  const input = useRef<HTMLInputElement>(null);
  const [over, setOver] = useState(false);
  const dragHandlers = acceptsDrop
    ? {
        onDragOver: (e: DragEvent) => {
          // without preventDefault the browser opens the dropped file instead
          e.preventDefault();
          setOver(true);
        },
        onDragLeave: () => setOver(false),
        onDrop: (e: DragEvent) => {
          e.preventDefault();
          setOver(false);
          onFiles(e.dataTransfer.files);
        },
      }
    : {};
  return (
    <>
      <button
        type="button"
        className={`dropzone ${over ? 'over' : ''} ${className}`}
        onClick={() => input.current?.click()}
        {...dragHandlers}
      >
        {children}
      </button>
      <input
        ref={input}
        type="file"
        accept={accept}
        multiple={multiple}
        hidden
        data-testid={inputTestId}
        onChange={(e) => {
          if (e.target.files) onFiles(e.target.files);
          // so that choosing the same file again still counts as a change
          e.target.value = '';
        }}
      />
    </>
  );
}
