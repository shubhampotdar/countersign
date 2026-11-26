/**
 * Version stamps. Every file the app hands out carries, in a custom document
 * property inside the package (docProps/custom.xml), which version it came
 * from. When a copy comes back (by email, from a shared drive...) we can place
 * it exactly: it becomes a draft against precisely what was sent.
 *
 * Custom properties are standard OOXML: Excel and Word keep them when saving,
 * and show them under File > Info > Properties > Advanced > Custom.
 */
import JSZip from 'jszip';

export interface Stamp {
  versionId: number;
  fileId: number;
  fileName: string;
  /** e.g. "Main version 3 (Sent to tenant)" */
  label: string;
  /** SHA-256 of the stored version the copy was made from */
  sha256: string;
  downloadedAt: string;
  downloadedBy?: string;
}

const NS = 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const VT = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';
const PREFIX = 'Countersign';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s: string) => s.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

const FIELDS: Array<[keyof Stamp, string]> = [
  ['versionId', 'VersionId'], ['fileId', 'FileId'], ['fileName', 'File'], ['label', 'Version'],
  ['sha256', 'Sha256'], ['downloadedAt', 'DownloadedAt'], ['downloadedBy', 'DownloadedBy'],
];

export async function stampPackage(buf: Buffer, stamp: Stamp): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buf);
  const path = 'docProps/custom.xml';
  let xml = (await zip.file(path)?.async('string')) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="${NS}" xmlns:vt="${VT}"></Properties>`;
  // drop any earlier Countersign stamp, keep everybody else's properties
  xml = xml.replace(new RegExp(`<property\\b[^>]*name="${PREFIX}[^"]*"[^>]*>[\\s\\S]*?</property>`, 'g'), '');
  let pid = Math.max(1, ...[...xml.matchAll(/pid="(\d+)"/g)].map((m) => +m[1]));
  const props = FIELDS.filter(([k]) => stamp[k] !== undefined && stamp[k] !== null)
    .map(([k, n]) => `<property fmtid="${FMTID}" pid="${++pid}" name="${PREFIX}${n}"><vt:lpwstr>${esc(String(stamp[k]))}</vt:lpwstr></property>`).join('');
  if (/<Properties\b[^>]*\/>/.test(xml)) xml = xml.replace(/<Properties\b([^>]*)\/>/, `<Properties$1>${props}</Properties>`);
  else xml = xml.replace('</Properties>', `${props}</Properties>`);
  if (!/xmlns:vt=/.test(xml)) xml = xml.replace('<Properties', `<Properties xmlns:vt="${VT}"`);
  zip.file(path, xml);
  let ct = await zip.file('[Content_Types].xml')!.async('string');
  if (!ct.includes('/docProps/custom.xml')) {
    ct = ct.replace('</Types>', '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>');
    zip.file('[Content_Types].xml', ct);
  }
  let rels = await zip.file('_rels/.rels')!.async('string');
  if (!rels.includes('docProps/custom.xml')) {
    rels = rels.replace('</Relationships>', '<Relationship Id="rIdCountersignStamp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>');
    zip.file('_rels/.rels', rels);
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

export async function readStamp(buf: Buffer): Promise<Stamp | null> {
  let zip: JSZip;
  try { zip = await JSZip.loadAsync(buf); } catch { return null; }
  const xml = await zip.file('docProps/custom.xml')?.async('string');
  if (!xml) return null;
  const values: Record<string, string> = {};
  for (const m of xml.matchAll(new RegExp(`<property\\b[^>]*name="${PREFIX}([^"]*)"[^>]*>[\\s\\S]*?<vt:\\w+>([\\s\\S]*?)</vt:\\w+>[\\s\\S]*?</property>`, 'g'))) values[m[1]] = unesc(m[2]);
  if (!values.VersionId || !values.FileId) return null;
  return {
    versionId: Number(values.VersionId), fileId: Number(values.FileId), fileName: values.File ?? '', label: values.Version ?? '',
    sha256: values.Sha256 ?? '', downloadedAt: values.DownloadedAt ?? '', downloadedBy: values.DownloadedBy,
  };
}
