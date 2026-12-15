/** The exact files the request is about, and every version of the draft, each by its SHA-256. */
import type { ReactElement } from 'react';
import type { EvidencePack } from '../../../shared/api/evidence';
import { absTime } from '../../format';
import { TableScroll } from '../../components/TableScroll';
import { Sha, who } from './parts';

export function ExactFiles({ hashes }: { hashes: EvidencePack['fileHashes'] }): ReactElement {
  return (
    <TableScroll label="Exact files">
      <table className="ev-table">
        <thead>
          <tr>
            <th>Role</th>
            <th>Version</th>
            <th>SHA-256</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td>Starting point</td>
            <td>{hashes.startingPoint?.label}</td>
            <td>
              <Sha hash={hashes.startingPoint?.sha256} />
            </td>
          </tr>
          <tr>
            <td>Final draft version (what was reviewed)</td>
            <td>{hashes.finalDraftVersion?.label}</td>
            <td>
              <Sha hash={hashes.finalDraftVersion?.sha256} />
            </td>
          </tr>
          {hashes.mainBeforeMerge ? (
            <tr>
              <td>Main just before merging</td>
              <td>{hashes.mainBeforeMerge.label}</td>
              <td>
                <Sha hash={hashes.mainBeforeMerge.sha256} />
              </td>
            </tr>
          ) : null}
          {hashes.mergedMain ? (
            <tr>
              <td>Merged result on Main</td>
              <td>{hashes.mergedMain.label}</td>
              <td>
                <Sha hash={hashes.mergedMain.sha256} />
              </td>
            </tr>
          ) : null}
        </tbody>
      </table>
    </TableScroll>
  );
}

export function Versions({ versions }: { versions: EvidencePack['versions'] }): ReactElement {
  return (
    <TableScroll label="Versions">
      <table className="ev-table">
        <thead>
          <tr>
            <th>Version</th>
            <th>Author</th>
            <th>When</th>
            <th>How / note</th>
            <th>SHA-256</th>
          </tr>
        </thead>
        <tbody>
          {versions.map((version) => (
            <tr key={version.version}>
              <td>Draft v{version.version}</td>
              <td>{who(version.author)}</td>
              <td>{absTime(version.at)}</td>
              <td>
                {version.how}: {version.message}
              </td>
              <td>
                <Sha hash={version.sha256} />
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </TableScroll>
  );
}
