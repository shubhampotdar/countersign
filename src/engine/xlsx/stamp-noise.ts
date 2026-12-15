/**
 * Countersign's stamp and the time a file was first saved: noise a
 * comparison leaves out of the package's parts (residue.ts, both formats'
 * unmodelled.ts).
 */

/**
 * A part without the noise a comparison leaves out beyond a save's
 * (common/saved-noise.ts): Countersign's stamp in the custom properties, and
 * the time the file was first saved, which a program writing a new file
 * sets to the moment it writes.
 */
export function withoutStamp(part: string, xml: string): string {
  if (/^docProps\/core\.xml$/i.test(part))
    return xml.replace(/<(dcterms:created)\b[^>]*>[\s\S]*?<\/\1>/g, '');
  // and the properties' numbers, which a stamp written again past them can leave apart
  return withoutStampProperties(part, xml).replace(
    /^docProps\/custom\.xml$/i.test(part) ? /\spid="[^"]*"/g : /(?!)/g,
    '',
  );
}

/**
 * The custom properties without Countersign's stamp, every other part as it
 * is: what the merge of the parts the engine does not compare leaves out
 * (unmodelled.ts), where a side's own change of when the file was first
 * saved is still a change to carry, and so is a number another property was
 * given (the stamp numbers its own past them and leaves theirs alone).
 */
export function withoutStampProperties(part: string, xml: string): string {
  if (!/^docProps\/custom\.xml$/i.test(part)) return xml;
  return xml.replace(
    /<(?:\w+:)?property\b[^>]*\bname="Countersign[^"]*"[^>]*>[\s\S]*?<\/(?:\w+:)?property>/g,
    '',
  );
}

/** Whether a part is a custom properties part left with no property once the stamp is taken out. */
export function isOnlyStamp(part: string, xml: string): boolean {
  return /^docProps\/custom\.xml$/i.test(part) && !/<(?:\w+:)?property\b/.test(xml);
}
