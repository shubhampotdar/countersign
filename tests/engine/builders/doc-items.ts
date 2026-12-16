/**
 * Documents with what they hold besides their body: a header and footer
 * (and a first-page header), footnotes, a link and a picture, each part
 * reached through the main part's relationships as Word writes them.
 */
import { buildZip, type RawEntry } from './zip';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NAMESPACES = `xmlns:w="${W}" xmlns:r="${R}" xmlns:v="urn:schemas-microsoft-com:vml"`;
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

export interface DocParagraph {
  text: string;
  /** footnotes referenced at the end of the paragraph */
  notes?: string[];
  /** a link to this address after the text */
  link?: string;
  /** the link's TargetMode as written (External when not given) */
  linkMode?: string;
  /** a picture after the text, of these bytes */
  picture?: string;
}

export interface DocBook {
  paragraphs: Array<string | DocParagraph>;
  header?: string;
  /** a text box in the default header, holding this text: after the header's text, or alone when the header is '' */
  headerBox?: string;
  footer?: string;
  firstHeader?: string;
  /** an even-page header, with “different odd and even pages” on in the settings */
  evenHeader?: string;
  /** a settings part even without an even-page header */
  settings?: boolean;
  /** this many paragraphs end a section of their own, each with the same headers and footers */
  sectionBreaks?: number;
  /** the body's section properties hold a tracked change whose old properties had a first page */
  trackedSection?: boolean;
}

const escape = (text: string): string =>
  text.replace(
    /[<&>"]/g,
    (c) => ({ '<': '&lt;', '&': '&amp;', '>': '&gt;', '"': '&quot;' })[c] ?? c,
  );

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;

const paragraphXml = (text: string): string => `<w:p>${run(text)}</w:p>`;

export function docWithItems(book: DocBook): Buffer {
  const rels: string[] = [];
  const types: string[] = [
    `<Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/>`,
  ];
  const entries: RawEntry[] = [];
  const part = (id: string, kind: 'header' | 'footer', name: string, text: string): void => {
    rels.push(`<Relationship Id="${id}" Type="${R}/${kind}" Target="${name}"/>`);
    types.push(`<Override PartName="/word/${name}" ContentType="${TYPE}.${kind}+xml"/>`);
    const root = kind === 'header' ? 'w:hdr' : 'w:ftr';
    const box =
      id === 'rIdH1' && book.headerBox !== undefined
        ? `<w:p><w:r><w:pict><v:shape style="width:100pt;height:40pt"><v:textbox><w:txbxContent>${paragraphXml(book.headerBox)}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`
        : '';
    entries.push({
      name: `word/${name}`,
      content: `${XML}<${root} ${NAMESPACES}>${text || !box ? paragraphXml(text) : ''}${box}</${root}>`,
    });
  };
  let references = '';
  if (book.header !== undefined) {
    part('rIdH1', 'header', 'header1.xml', book.header);
    references += '<w:headerReference w:type="default" r:id="rIdH1"/>';
  }
  if (book.firstHeader !== undefined) {
    part('rIdH2', 'header', 'header2.xml', book.firstHeader);
    references += '<w:headerReference w:type="first" r:id="rIdH2"/>';
  }
  if (book.evenHeader !== undefined) {
    part('rIdH3', 'header', 'header3.xml', book.evenHeader);
    references += '<w:headerReference w:type="even" r:id="rIdH3"/>';
  }
  if (book.evenHeader !== undefined || book.settings) {
    rels.push(`<Relationship Id="rIdS" Type="${R}/settings" Target="settings.xml"/>`);
    types.push(`<Override PartName="/word/settings.xml" ContentType="${TYPE}.settings+xml"/>`);
    entries.push({
      name: 'word/settings.xml',
      content: `${XML}<w:settings ${NAMESPACES}><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>${book.evenHeader !== undefined ? '<w:evenAndOddHeaders/>' : ''}<w:characterSpacingControl w:val="doNotCompress"/><w:compat/></w:settings>`,
    });
  }
  if (book.footer !== undefined) {
    part('rIdF1', 'footer', 'footer1.xml', book.footer);
    references += '<w:footerReference w:type="default" r:id="rIdF1"/>';
  }
  const notes: string[] = [];
  let pictures = 0;
  const body = book.paragraphs
    .map((entry, index) => {
      const paragraph = typeof entry === 'string' ? { text: entry } : entry;
      const breaks = index < (book.sectionBreaks ?? 0);
      let xml = run(paragraph.text);
      for (const note of paragraph.notes ?? []) {
        notes.push(note);
        xml += `<w:r><w:footnoteReference w:id="${notes.length}"/></w:r>`;
      }
      if (paragraph.link !== undefined) {
        const id = `rIdL${rels.length + 1}`;
        rels.push(
          `<Relationship Id="${id}" Type="${R}/hyperlink" Target="${escape(paragraph.link)}" TargetMode="${paragraph.linkMode ?? 'External'}"/>`,
        );
        xml += `<w:hyperlink r:id="${id}">${run('link')}</w:hyperlink>`;
      }
      if (paragraph.picture !== undefined) {
        pictures++;
        const id = `rIdP${pictures}`;
        rels.push(
          `<Relationship Id="${id}" Type="${R}/image" Target="media/image${pictures}.png"/>`,
        );
        entries.push({
          name: `word/media/image${pictures}.png`,
          content: Buffer.from(paragraph.picture),
        });
        xml += `<w:r><w:pict><v:shape><v:imagedata r:id="${id}"/></v:shape></w:pict></w:r>`;
      }
      return breaks
        ? `<w:p><w:pPr><w:sectPr>${references}</w:sectPr></w:pPr>${xml}</w:p>`
        : `<w:p>${xml}</w:p>`;
    })
    .join('');
  if (notes.length) {
    rels.push(`<Relationship Id="rIdN" Type="${R}/footnotes" Target="footnotes.xml"/>`);
    types.push(`<Override PartName="/word/footnotes.xml" ContentType="${TYPE}.footnotes+xml"/>`);
    entries.push({
      name: 'word/footnotes.xml',
      content: `${XML}<w:footnotes ${NAMESPACES}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${notes
        .map(
          (note, i) =>
            `<w:footnote w:id="${i + 1}"><w:p><w:r><w:footnoteRef/></w:r>${run(` ${note}`)}</w:p></w:footnote>`,
        )
        .join('')}</w:footnotes>`,
    });
  }
  const tracked = book.trackedSection
    ? '<w:sectPrChange w:id="90" w:author="Ann" w:date="2026-01-01T00:00:00Z"><w:sectPr><w:titlePg/></w:sectPr></w:sectPrChange>'
    : '';
  const sectPr = `<w:sectPr>${references}${book.firstHeader !== undefined ? '<w:titlePg/>' : ''}${tracked}</w:sectPr>`;
  return buildZip([
    {
      name: '[Content_Types].xml',
      content: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${pictures ? '<Default Extension="png" ContentType="image/png"/>' : ''}${types.join('')}</Types>`,
    },
    {
      name: '_rels/.rels',
      content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    },
    {
      name: 'word/document.xml',
      content: `${XML}<w:document ${NAMESPACES}><w:body>${body}${sectPr}</w:body></w:document>`,
    },
    {
      name: 'word/_rels/document.xml.rels',
      content: `${XML}<Relationships xmlns="${PR}">${rels.join('')}</Relationships>`,
    },
    ...entries,
  ]);
}
