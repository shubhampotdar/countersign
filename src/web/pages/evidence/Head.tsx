/** The top of the evidence pack: what the request is, where, by whom, and when the pack was made. */
import type { ReactElement } from 'react';
import type { EvidencePack } from '../../../shared/api/evidence';
import { absTime } from '../../format';
import { who, type ChangeRequestFacts } from './parts';
import { SignatureState } from './SignatureState';

export function Head({ pack, cr }: { pack: EvidencePack; cr: ChangeRequestFacts }): ReactElement {
  return (
    <div className="ev-head">
      <div className="small muted">CHANGE-CONTROL RECORD · {pack.format}</div>
      <h1>
        #{cr.number} {cr.title}
      </h1>
      <div className="ev-meta">
        <span>
          <b>Status:</b> {cr.status}
        </span>
        <span>
          <b>File:</b> {cr.file}
        </span>
        <span>
          <b>Workspace:</b> {cr.workspace}
        </span>
        <span>
          <b>Author:</b> {who(cr.author)}
        </span>
        <span>
          <b>Opened:</b> {absTime(cr.openedAt)}
        </span>
        {cr.mergedAt ? (
          <span>
            <b>Merged:</b> {absTime(cr.mergedAt)} by {who(cr.mergedBy)}
          </span>
        ) : null}
      </div>
      <div className="tiny muted">
        Generated {absTime(pack.generatedAt)} for {who(pack.generatedBy)} by {pack.generator}. File
        fingerprints are SHA-256 of the exact bytes.
      </div>
      <SignatureState signature={pack.signature} />
    </div>
  );
}
