/**
 * What is not footage: designed cards (which narration lines they cover), chapter names and the colours of the
 * five kinds of change (taken from the app's own stylesheet so cards and screens match). The people and the
 * property are the demo's fictional ones.
 */
export const FPS = 30;
export const LEAD = 0.6; // seconds of picture before the voice starts
export const TAIL = 1.6; // seconds after the last word

export const KIND = {
  input: { name: 'Input change', fill: '#fbe7a6', line: '#c99a06' },
  formula: { name: 'Formula change', fill: '#e7defc', line: '#7c4dd6' },
  recalc: { name: 'Recalculated', fill: '#eef3fa', line: '#9fb3d4' },
  ins: { name: 'Inserted', fill: '#e3f4e6', line: '#2f9e4f' },
  del: { name: 'Deleted', fill: '#fbe4e2', line: '#d1453b' },
};

export const CHAPTERS = [
  { beat: 'intro', title: 'The problem', chip: null },
  { beat: 'tour', title: 'Reading an Excel diff', chip: 'Reading an Excel diff' },
  { beat: 'kinds', title: 'Five kinds of change', chip: null },
  { beat: 'outputs', title: 'What it does to the outputs', chip: 'What it does to the outputs' },
  { beat: 'review', title: 'Review, checks, conflicts and merge', chip: null },
  { beat: 'comment', title: 'Comments on a cell', chip: 'Comments on a cell' },
  { beat: 'lease', title: 'Word documents', chip: null },
  { beat: 'close', title: 'Close', chip: null },
];

/** cards: shown from the start of `from` to the end of `to` (narration line ids) */
export const CARDS = [
  {
    from: 'i1',
    to: 'i1',
    card: {
      type: 'people',
      kicker: '120 Harbor Way Acquisition',
      title: 'Five people. One model. One lease.',
      people: [
        ['PR', 'Priya', 'Analyst', '#2563eb'],
        ['MC', 'Marcus', 'Associate', '#0f766e'],
        ['EV', 'Elena', 'Vice President', '#7c3aed'],
        ['DO', 'David', 'General Counsel', '#c2410c'],
        ['SW', 'Sarah', 'Managing Partner', '#b45309'],
      ],
      files: ['Harbor Way Acquisition Model.xlsx', 'Office Lease - Suite 410.docx'],
    },
  },
  {
    from: 'i2',
    to: 'i2',
    card: {
      type: 'question',
      lines: [
        'Model v7 FINAL (2).xlsx',
        'Model v7 FINAL – EV comments.xlsx',
        'Lease – tenant redline v3.docx',
      ],
      title: 'Who changed what?',
      sub: 'And does it matter?',
    },
  },
  {
    from: 'k0',
    to: 'k0',
    card: {
      type: 'kinds',
      title: 'Five kinds of change in a spreadsheet',
      kinds: [
        ['input', 'Someone typed a different number or text'],
        ['formula', 'The calculation itself was rewritten'],
        ['recalc', 'Nobody touched it: something upstream changed'],
        ['ins', 'A row or column was added'],
        ['del', 'A row or column was removed'],
      ],
    },
  },
  {
    from: 'k1',
    to: 'k1',
    card: {
      type: 'kind',
      n: 1,
      kind: 'input',
      def: 'Someone typed a different number, or different text, into a cell.',
      example: 'vacancy  6.0%  →  5.5%',
    },
  },
  {
    from: 'k2',
    to: 'k2',
    card: {
      type: 'kind',
      n: 2,
      kind: 'formula',
      def: 'The calculation itself was rewritten.',
      example: '=…B14/Assumptions!$B$5  →  =…B14/Assumptions!$B$39',
    },
  },
  {
    from: 'k3',
    to: 'k3',
    card: {
      type: 'kind',
      n: 3,
      kind: 'recalc',
      def: 'Nobody typed here. Same formula, new result, because something upstream changed.',
      example: 'a downstream effect, not an edit',
    },
  },
  {
    from: 'k4',
    to: 'k4',
    card: {
      type: 'kind',
      n: 4,
      kind: 'ins',
      def: 'A whole row or column was added.',
      example: '+ two tenant rows   + a parking column',
    },
  },
  {
    from: 'k5',
    to: 'k5',
    card: {
      type: 'kind',
      n: 5,
      kind: 'del',
      def: 'A whole row or column was removed.',
      example: '− a tenant row   − a column',
    },
  },
  {
    from: 'r0',
    to: 'r0',
    card: {
      type: 'analogy',
      title: 'A pull request, for spreadsheets and documents',
      rows: [
        ['Pull request', 'Change request'],
        ['main branch', 'Main, the agreed version'],
        ['Code review and approvals', 'Reviewers and approvals'],
        ['CI checks', 'Automatic checks on every version'],
        ['Merge conflicts', 'Resolve conflicts, cell by cell'],
        ['Merge', 'Merge into Main, verified'],
      ],
    },
  },
  {
    from: 'l0',
    to: 'l0',
    card: {
      type: 'chapter',
      kicker: 'Same workflow',
      title: 'Word documents',
      sub: 'Redline, comments on a paragraph, approval, merge',
    },
  },
  {
    from: 'x1',
    to: 'x2',
    card: {
      type: 'end',
      title: 'Countersign',
      sub: 'Change requests for the spreadsheets and documents your deals run on.',
      points: ['What changed', 'What it does to the numbers', 'Who approved it'],
      note: 'Proof of concept · fictional people and data',
    },
  },
];
