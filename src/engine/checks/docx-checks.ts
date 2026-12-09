/** Checks for documents: unfilled drafting placeholders and broken section references. */
import { plural } from '../common/text';
import { normText, type DocDiff } from '../docx/diff';
import type { DocModel } from '../docx/parse';
import type { CheckDefinition, CheckFinding } from './types';

type DocxCheck = CheckDefinition<DocModel, DocDiff>;

/** [●], [TBD], [insert date], [ ] and the like, plus a bare TBD or TBC. */
const PLACEHOLDER =
  /\[\s*(?:●|•|\.{3}|_{2,}|x{2,}|tbd|tbc|insert[^\]]*|date|amount|name)\s*\]|\bTBD\b|\bTBC\b|\[\s*\]/i;

/** A numbered heading or clause: "7.2 Rent", "Section 4. Term", "3) Notices". */
const CLAUSE_NUMBER = /^\s*(?:section\s+)?(\d+(?:\.\d+)*)[.)]?\s+\S/i;

/** A reference to a clause in running text: "Section 7.2", "Sections 4". */
const SECTION_REFERENCE = /\bSections?\s+(\d+(?:\.\d+)*)/gi;

/** A finding quotes the paragraph's first characters. */
const QUOTE_LENGTH = 90;

const placeholders: DocxCheck = {
  key: 'docx.placeholders',
  name: 'No unfilled placeholders',
  description:
    'Fails if the document still contains drafting placeholders such as [●], [TBD] or [insert date].',
  kinds: ['docx'],
  run({ head }) {
    const findings: CheckFinding[] = [];
    head.blocks.forEach((block, i) => {
      const match = PLACEHOLDER.exec(block.text);
      if (!match) return;
      findings.push({
        location: `Paragraph ${i + 1}`,
        block: i,
        message: `“${match[0]}” in: ${normText(block.text).slice(0, QUOTE_LENGTH)}…`,
      });
    });
    if (!findings.length)
      return { status: 'passed', summary: 'No [●] / [TBD] placeholders', findings };
    return {
      status: 'failed',
      summary: `${plural(findings.length, 'placeholder')} left to fill`,
      findings,
    };
  },
};

const crossReferences: DocxCheck = {
  key: 'docx.cross-references',
  name: 'Section references are valid',
  description:
    'Every “Section 7.2” style reference must point to a numbered heading or clause that exists.',
  kinds: ['docx'],
  run({ head }) {
    const numbers = new Set<string>();
    for (const block of head.blocks) {
      const match = CLAUSE_NUMBER.exec(block.text);
      if (match) numbers.add(match[1]);
    }
    const findings: CheckFinding[] = [];
    let references = 0;
    head.blocks.forEach((block, i) => {
      for (const match of block.text.matchAll(SECTION_REFERENCE)) {
        references++;
        if (numbers.has(match[1])) continue;
        findings.push({
          location: `Paragraph ${i + 1}`,
          block: i,
          message: `Refers to Section ${match[1]}, which does not exist`,
        });
      }
    });
    if (!references) return { status: 'neutral', summary: 'No section references found', findings };
    if (!findings.length)
      return {
        status: 'passed',
        summary: `${plural(references, 'section reference')} all valid`,
        findings,
      };
    return {
      status: 'failed',
      summary: plural(findings.length, 'broken section reference'),
      findings,
    };
  },
};

export const docxChecks: DocxCheck[] = [placeholders, crossReferences];
