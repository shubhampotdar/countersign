/** Hands a fetched file to the browser to save, under its own name. */

/** Long enough for the browser to have read the file; the address is let go after. */
const KEEP_ADDRESS_MS = 60_000;

export function saveFile(file: File): void {
  const address = URL.createObjectURL(file);
  const link = document.createElement('a');
  link.href = address;
  link.download = file.name;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(address), KEEP_ADDRESS_MS);
}
