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
  /** a picture after the text, of these bytes */
  picture?: string;
}

export interface DocBook {
  paragraphs: Array<string | DocParagraph>;
  header?: string;
  footer?: string;
  firstHeader?: string;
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
    entries.push({
      name: `word/${name}`,
      content: `${XML}<${root} ${NAMESPACES}>${paragraphXml(text)}</${root}>`,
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
  if (book.footer !== undefined) {
    part('rIdF1', 'footer', 'footer1.xml', book.footer);
    references += '<w:footerReference w:type="default" r:id="rIdF1"/>';
  }
  const notes: string[] = [];
  let pictures = 0;
  const body = book.paragraphs
    .map((entry) => {
      const paragraph = typeof entry === 'string' ? { text: entry } : entry;
      let xml = run(paragraph.text);
      for (const note of paragraph.notes ?? []) {
        notes.push(note);
        xml += `<w:r><w:footnoteReference w:id="${notes.length}"/></w:r>`;
      }
      if (paragraph.link !== undefined) {
        const id = `rIdL${rels.length + 1}`;
        rels.push(
          `<Relationship Id="${id}" Type="${R}/hyperlink" Target="${escape(paragraph.link)}" TargetMode="External"/>`,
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
      return `<w:p>${xml}</w:p>`;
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
  const sectPr = `<w:sectPr>${references}${book.firstHeader !== undefined ? '<w:titlePg/>' : ''}</w:sectPr>`;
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
