/**
 * The demo's engine task (D9): a draft's latest version edited as if in
 * Office. Workers load it only when demo mode is on.
 */
import type { FileKind } from '../../engine';
import { sampleEditDocx, sampleEditXlsx } from './sample-edits';
import { refusingWith, type WorkContext } from '../work/tasks/context';

export const DEMO_TASKS = {
  async sampleEdit(
    _ctx: WorkContext,
    args: { kind: FileKind; bytes: Uint8Array; mistake: boolean },
  ): Promise<Uint8Array> {
    const bytes = Buffer.from(args.bytes.buffer, args.bytes.byteOffset, args.bytes.byteLength);
    // the sample edit only knows the layout of the sample files
    return refusingWith(
      'The sample edit only knows the sample files, and this is not one of them.',
      () =>
        args.kind === 'xlsx'
          ? sampleEditXlsx(bytes, { mistake: args.mistake })
          : sampleEditDocx(bytes),
    );
  },
};
