/**
 * What every save of an Office file changes without anyone changing the
 * file: the time, author and revision of the last save in the core
 * properties; the statistics the application counts in the application
 * properties; revision ids, proofing state and zoom in Word's settings. The
 * unmodelled merges (xlsx/unmodelled.ts, docx/unmodelled.ts) compare parts
 * without them, so a save is not a change.
 */
export function withoutSavedNoise(part: string, xml: string): string {
  if (/^docProps\/core\.xml$/i.test(part))
    return xml.replace(
      /<(dcterms:modified|cp:lastModifiedBy|cp:revision|cp:lastPrinted)\b[^>]*>[\s\S]*?<\/\1>/g,
      '',
    );
  if (/^docProps\/app\.xml$/i.test(part))
    return xml.replace(
      /<(TotalTime|Pages|Words|Characters|CharactersWithSpaces|Lines|Paragraphs|Application|AppVersion|HeadingPairs|TitlesOfParts|DocSecurity)\b[^>]*>[\s\S]*?<\/\1>|<(HeadingPairs|TitlesOfParts)\b[^>]*\/>/g,
      '',
    );
  if (/^word\/settings\.xml$/i.test(part))
    return xml
      .replace(/<w:rsids>[\s\S]*?<\/w:rsids>/, '')
      .replace(/<w:proofState\b[^>]*\/>/, '')
      .replace(/<w:zoom\b[^>]*\/>/, '');
  return xml;
}
