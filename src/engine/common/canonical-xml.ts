/**
 * XML in a canonical form, so two saves of the same content compare equal: the
 * unmodelled merges (xlsx/unmodelled.ts, docx/unmodelled.ts) compare parts so.
 */

/** Attributes that say nothing about content: namespace declarations, revision ids, ignorable lists. */
const NOISE_ATTRIBUTE = /^(xmlns(:.*)?|mc:Ignorable|xr\d*:uid|xr\d*:revisionPtr)$/;

/** XML in a form that two saves of the same content share. */
export function canonicalXml(xml: string): string {
  return xml
    .replace(/<\?xml[^>]*\?>/, '')
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/>\s+</g, '><')
    .replace(
      /<([A-Za-z_][\w.:-]*)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g,
      (_, name: string, attrs: string, slash: string) => {
        const list = [...attrs.matchAll(/([^\s=]+)\s*=\s*("[^"]*"|'[^']*')/g)]
          .filter((match) => !NOISE_ATTRIBUTE.test(match[1]))
          .map(
            (match) =>
              `${match[1].replace(/^\w+:/, (prefix) => (prefix === 'r:' ? prefix : ''))}=${match[2].slice(1, -1)}`,
          )
          .toSorted();
        return `<${name.replace(/^\w+:/, '')}${list.map((a) => ` ${a}`).join('')}${slash}>`;
      },
    )
    .replace(/<\/\w+:/g, '</')
    .trim();
}
