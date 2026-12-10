/**
 * Signed evidence packs (Ed25519 over canonical JSON) and stamps that carry
 * an HMAC: what verifies, and every way a check can fail.
 */
import { generateKeyPairSync } from 'node:crypto';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  canonicalJson,
  publicKeyId,
  signEvidence,
  verifyEvidence,
} from '../../src/engine/evidence';
import { readStamp, stampPackage, type Stamp } from '../../src/engine/stamp';
import { makeXlsx, must } from '../helpers';

function keyPair(type: 'ed25519' | 'ed448' = 'ed25519'): { privateKey: string; publicKey: string } {
  const pair = type === 'ed25519' ? generateKeyPairSync('ed25519') : generateKeyPairSync('ed448');
  return {
    privateKey: pair.privateKey.export({ type: 'pkcs8', format: 'pem' }).toString(),
    publicKey: pair.publicKey.export({ type: 'spki', format: 'pem' }).toString(),
  };
}

const PACK = {
  format: 'countersign.evidence/1',
  generatedAt: '2026-12-10T09:00:00.000Z',
  changeRequest: { number: 13, title: 'Rent growth from the broker’s survey', mergedBy: null },
  fileHashes: { algorithm: 'SHA-256', mergedMain: { sha256: 'ab'.repeat(32), size: 61698 } },
  reviews: [{ reviewer: 'Elena Park', decision: 'approved', comment: undefined }],
};

describe('canonical JSON', () => {
  it('writes the example of RFC 8785, section 3.2.4', () => {
    const input =
      '{"numbers": [333333333.33333329, 1E30, 4.50, 2e-3, 0.000000000000000000000000001], ' +
      '"string": "\\u20ac$\\u000F\\u000aA\'\\u0042\\u0022\\u005c\\\\\\"\\/", ' +
      '"literals": [null, true, false]}';
    expect(canonicalJson(JSON.parse(input))).toBe(
      '{"literals":[null,true,false],"numbers":[333333333.3333333,1e+30,4.5,0.002,1e-27],' +
        '"string":"€$\\u000f\\nA\'B\\"\\\\\\\\\\"/"}',
    );
  });

  it('sorts keys at every level and leaves out undefined properties', () => {
    expect(canonicalJson({ b: [{ z: 1, a: 2 }], a: undefined, c: { y: true, x: null } })).toBe(
      '{"b":[{"a":2,"z":1}],"c":{"x":null,"y":true}}',
    );
  });

  it('refuses what is not JSON data, naming where it is', () => {
    expect(() => canonicalJson({ amounts: [1, Number.NaN] })).toThrow('value.amounts[1]');
    expect(() => canonicalJson({ at: new Date(0) })).toThrow('value.at is not JSON data');
    expect(() => canonicalJson({ name: '\ud800' })).toThrow('unpaired surrogate');
    expect(() => canonicalJson(() => 1)).toThrow(TypeError);
  });
});

describe('evidence signatures', () => {
  const instance = keyPair();

  it('verifies a signed pack, also after its keys are reordered by a JSON round trip', () => {
    const signed = signEvidence(PACK, instance.privateKey);
    expect(signed.signature.keyId).toBe(publicKeyId(instance.publicKey));
    expect(signed.signature.keyId).toMatch(/^sha256:[0-9a-f]{64}$/);
    const reread: unknown = JSON.parse(JSON.stringify(signed, null, 2));
    expect(verifyEvidence(reread, instance.publicKey)).toEqual({
      ok: true,
      keyId: signed.signature.keyId,
    });
    const { signature, ...content } = signed;
    const reordered = { signature, ...content };
    expect(verifyEvidence(reordered, instance.publicKey).ok).toBe(true);
  });

  it('finds a pack changed after signing', () => {
    const signed = signEvidence(PACK, instance.privateKey);
    const altered = structuredClone(signed);
    altered.fileHashes.mergedMain.size = 61699;
    expect(verifyEvidence(altered, instance.publicKey)).toMatchObject({
      ok: false,
      problem: 'altered',
    });
    const forged = { ...signed, signature: { ...signed.signature, value: 'A'.repeat(88) } };
    expect(verifyEvidence(forged, instance.publicKey)).toMatchObject({ problem: 'altered' });
  });

  it('says when a pack was signed by another instance, or not signed at all', () => {
    const elsewhere = signEvidence(PACK, keyPair().privateKey);
    const verdict = verifyEvidence(elsewhere, instance.publicKey);
    expect(verdict).toMatchObject({ ok: false, problem: 'other-key' });
    expect(verifyEvidence(PACK, instance.publicKey)).toMatchObject({ problem: 'unsigned' });
    expect(verifyEvidence([PACK], instance.publicKey)).toMatchObject({ problem: 'malformed' });
    const odd = { ...PACK, signature: { algorithm: 'RSA' } };
    expect(verifyEvidence(odd, instance.publicKey)).toMatchObject({ problem: 'malformed' });
  });

  it('replaces an earlier signature when a pack is signed again', () => {
    const once = signEvidence(PACK, keyPair().privateKey);
    const again = signEvidence(once, instance.privateKey);
    expect(verifyEvidence(again, instance.publicKey).ok).toBe(true);
  });

  it('refuses keys that are not Ed25519', () => {
    expect(() => signEvidence(PACK, keyPair('ed448').privateKey)).toThrow('not an Ed25519 key');
    expect(() => publicKeyId(keyPair('ed448').publicKey)).toThrow('not an Ed25519 key');
  });
});

/** Rewrite the custom properties part of a package. */
async function editProperties(file: Buffer, edit: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const part = must(zip.file('docProps/custom.xml'), 'docProps/custom.xml');
  zip.file('docProps/custom.xml', edit(await part.async('string')));
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('signed version stamps', () => {
  const STAMP: Stamp = {
    versionId: 3,
    fileId: 7,
    fileName: 'Harbor Way Model & <draft> ’s.xlsx',
    label: 'Main version 3 (Sent to lender)',
    sha256: 'cd'.repeat(32),
    downloadedAt: '2026-12-10T09:00:00.000Z',
    downloadedBy: 'Sarah Lin',
  };
  const secret = 'the instance stamp secret';

  it('reads back a stamp it wrote as verified', async () => {
    const stamped = await stampPackage(await makeXlsx({ S: [['a']] }), STAMP, { secret });
    expect(await readStamp(stamped, { secret })).toEqual({ stamp: STAMP, verified: true });
  });

  it('reads an edited stamp, or one checked with another secret, as not verified', async () => {
    const stamped = await stampPackage(await makeXlsx({ S: [['a']] }), STAMP, { secret });
    const edited = await editProperties(stamped, (xml) =>
      xml.replace('<vt:lpwstr>3</vt:lpwstr>', '<vt:lpwstr>4</vt:lpwstr>'),
    );
    expect(await readStamp(edited, { secret })).toEqual({
      stamp: { ...STAMP, versionId: 4 },
      verified: false,
    });
    expect((await readStamp(stamped, { secret: 'another secret' }))?.verified).toBe(false);
  });

  it('reads a stamp without a signature, as the proof of concept wrote them, as not verified', async () => {
    const stamped = await stampPackage(await makeXlsx({ S: [['a']] }), STAMP, { secret });
    const unsigned = await editProperties(stamped, (xml) =>
      xml.replace(/<property\b[^>]*name="CountersignSignature"[^>]*>.*?<\/property>/, ''),
    );
    expect(await readStamp(unsigned, { secret })).toEqual({ stamp: STAMP, verified: false });
  });

  it('still verifies after another program rewrites the escaping of the values', async () => {
    const stamped = await stampPackage(await makeXlsx({ S: [['a']] }), STAMP, { secret });
    const rewritten = await editProperties(stamped, (xml) =>
      xml.replace('&amp; &lt;draft&gt;', '&#38; &#x3C;draft&#62;'),
    );
    expect((await readStamp(rewritten, { secret }))?.verified).toBe(true);
  });

  it('writes a stamp without an HMAC when no secret is given, and verifies nothing without one', async () => {
    const file = await makeXlsx({ S: [['a']] });
    const unsigned = await stampPackage(file, STAMP);
    const xml = await must(
      (await JSZip.loadAsync(unsigned)).file('docProps/custom.xml'),
      'docProps/custom.xml',
    ).async('string');
    expect(xml).not.toContain('CountersignSignature');
    expect(await readStamp(unsigned)).toEqual({ stamp: STAMP, verified: false });
    expect(await readStamp(unsigned, { secret })).toEqual({ stamp: STAMP, verified: false });
    const signed = await stampPackage(file, STAMP, { secret });
    expect(await readStamp(signed)).toEqual({ stamp: STAMP, verified: false });
  });

  it('replaces an earlier stamp and finds none in a file never stamped', async () => {
    const file = await makeXlsx({ S: [['a']] });
    expect(await readStamp(file, { secret })).toBeNull();
    const twice = await stampPackage(
      await stampPackage(file, STAMP, { secret }),
      { ...STAMP, versionId: 9 },
      { secret },
    );
    const reading = must(await readStamp(twice, { secret }), 'the stamp');
    expect(reading).toEqual({ stamp: { ...STAMP, versionId: 9 }, verified: true });
    const xml = await must(
      (await JSZip.loadAsync(twice)).file('docProps/custom.xml'),
      'part',
    ).async('string');
    expect(xml.match(/name="CountersignSignature"/g)).toHaveLength(1);
  });

  it('stamps custom properties named in another case under their own name, keeping what they hold', async () => {
    const zip = await JSZip.loadAsync(await makeXlsx({ S: [['a']] }));
    const props =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpwstr>Harbor</vt:lpwstr></property></Properties>';
    zip.file('docProps/Custom.xml', props);
    const types = must(zip.file('[Content_Types].xml'), 'types');
    zip.file(
      '[Content_Types].xml',
      (await types.async('string')).replace(
        '</Types>',
        '<Override PartName="/docProps/Custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>',
      ),
    );
    const file = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    const stamped = await stampPackage(file, STAMP, { secret });
    expect(await readStamp(stamped, { secret })).toEqual({ stamp: STAMP, verified: true });
    const out = await JSZip.loadAsync(stamped);
    expect(Object.keys(out.files).filter((name) => /custom\.xml$/i.test(name))).toEqual([
      'docProps/Custom.xml',
    ]);
    expect(await must(out.file('docProps/Custom.xml'), 'part').async('string')).toContain('Harbor');
  });
});
