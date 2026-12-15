/** The merge box of a merged request: the version it made, and the merge's self-check. */
import type { ReactElement } from 'react';
import { Download, GitMerge, ShieldCheck, XCircle } from 'lucide-react';
import type { ChangeRequestPageData, MergeRecord } from '../../../../shared/api/change-requests';
import type { MergeWriter } from '../../../../shared/api/records';
import { T } from '../../../../shared/glossary';
import { SelfCheckProblems } from '../../../components/self-check-problems';
import { Person, Time } from '../../../components/ui';
import { VersionDownload } from '../../../components/DownloadButton';
import { MergeLosses } from '../../../components/MergeLosses';
import { plural } from '../../../format';

export function MergedBox({ data }: { data: ChangeRequestPageData }): ReactElement {
  const { cr, mergedVersion, mergeRecord } = data;
  return (
    <div className="merge-box" data-testid="merge-box">
      <div className="mb-row">
        <span className="mb-ic merged">
          <GitMerge size={16} />
        </span>
        <div className="grow">
          <b>
            Merged into {T.main} as version {mergedVersion?.number}
          </b>
          {cr.mergedBy && cr.mergedAt ? (
            <div className="small muted mt-sm">
              by <Person id={cr.mergedBy} withAvatar={false} /> <Time iso={cr.mergedAt} />
            </div>
          ) : null}
        </div>
        {mergedVersion ? (
          <VersionDownload
            version={mergedVersion}
            fileName={data.file.name}
            className="btn sm"
            icon={<Download size={13} />}
            words="Download merged file"
          />
        ) : null}
      </div>
      {mergeRecord?.selfCheck ? (
        <div className="mb-row">
          <VerifiedLine record={mergeRecord} />
        </div>
      ) : null}
      {mergeRecord?.lost?.length || mergeRecord?.notCarried?.length ? (
        <div className="mb-row">
          <MergeLosses
            lost={mergeRecord.lost}
            notCarried={mergeRecord.notCarried}
            notCarriedCount={mergeRecord.notCarriedCount}
          />
        </div>
      ) : null}
    </div>
  );
}

/** How the merged file was written, said after the verdict. */
const WRITER_NOTE: Record<MergeWriter, string> = {
  patch: 'Written by patching Main’s file: everything not edited is byte-for-byte unchanged.',
  copy: '',
  rebuild: 'The file was rebuilt.',
};

/** The self-check of a merge: what was confirmed present in the merged file, or why it was refused. */
function VerifiedLine({ record }: { record: MergeRecord }): ReactElement | null {
  const check = record.selfCheck;
  if (!check) return null;
  if (!check.ok) {
    return (
      <div className="notice grow">
        <XCircle size={16} />{' '}
        <div>
          <b>Merge refused by its self-check.</b>
          <SelfCheckProblems residue={check.residue} wayThrough={check.wayThrough} />
        </div>
      </div>
    );
  }
  const { fromDraft, fromMain, decisions } = check.confirmed;
  const decided = decisions ? `, plus ${plural(decisions, 'recorded decision')}` : '';
  const verdict =
    check.note ??
    `The merged file was re-read and compared with both sides: ${plural(fromDraft, 'change')} from the draft and ${fromMain} from Main are present${decided}, and nothing else differs.`;
  // anything not patched in place or copied as it was counts as rebuilt
  const writerNote = WRITER_NOTE[record.writer ?? 'rebuild'];
  return (
    <div className="verified grow" data-testid="merge-verified">
      <ShieldCheck size={16} style={{ flex: 'none', marginTop: 1 }} />
      <div>
        <b>Merge verified.</b> {verdict} <span className="muted">{writerNote}</span>
        {record.notices.length > 0 ? <div className="mt-sm">{record.notices.join(' ')}</div> : null}
      </div>
    </div>
  );
}
