import type { CheckDefinition, CheckFinding } from './types';
import type { DocModel } from '../docx/parse';
import type { DocDiff } from '../docx/diff';
import { normText } from '../docx/diff';

type DocxCheck = CheckDefinition<DocModel, DocDiff>;

const PLACEHOLDER = /\[\s*(?:●|•|\.{3}|_{2,}|x{2,}|tbd|tbc|insert[^\]]*|date|amount|name)\s*\]|\bTBD\b|\bTBC\b|\[\s*\]/i;

export const placeholders: DocxCheck = {
  key: 'docx.placeholders',
  name: 'No unfilled placeholders',
  description: 'Fails if the document still contains drafting placeholders such as [●], [TBD] or [insert date].',
  kinds: ['docx'],
  run({ head }) {
    const findings: CheckFinding[] = [];
    head.blocks.forEach((b, i) => {
      const m = PLACEHOLDER.exec(b.text);
      if (m) findings.push({ location: `Paragraph ${i + 1}`, block: i, message: `“${m[0]}” in: ${normText(b.text).slice(0, 90)}…` });
    });
    return findings.length
      ? { status: 'failed', summary: `${findings.length} placeholder${findings.length === 1 ? '' : 's'} left to fill`, findings }
      : { status: 'passed', summary: 'No [●] / [TBD] placeholders', findings };
  },
};

export const crossReferences: DocxCheck = {
  key: 'docx.cross-references',
  name: 'Section references are valid',
  description: 'Every “Section 7.2” style reference must point to a numbered heading or clause that exists.',
  kinds: ['docx'],
  run({ head }) {
    const numbers = new Set<string>();
    for (const b of head.blocks) {
      const m = /^\s*(?:section\s+)?(\d+(?:\.\d+)*)[.)]?\s+\S/i.exec(b.text);
      if (m) numbers.add(m[1]);
    }
    const findings: CheckFinding[] = [];
    let refs = 0;
    head.blocks.forEach((b, i) => {
      for (const m of b.text.matchAll(/\bSections?\s+(\d+(?:\.\d+)*)/gi)) {
        refs++;
        if (!numbers.has(m[1])) findings.push({ location: `Paragraph ${i + 1}`, block: i, message: `Refers to Section ${m[1]}, which does not exist` });
      }
    });
    if (!refs) return { status: 'neutral', summary: 'No section references found', findings };
    return findings.length
      ? { status: 'failed', summary: `${findings.length} broken section reference${findings.length === 1 ? '' : 's'}`, findings }
      : { status: 'passed', summary: `${refs} section reference${refs === 1 ? '' : 's'} all valid`, findings };
  },
};

export const docxChecks: DocxCheck[] = [placeholders, crossReferences];
