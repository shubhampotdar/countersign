/** The files of a workspace, each with its Main version and what is in progress on it. */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { GitPullRequest } from 'lucide-react';
import type { WorkspaceFile } from '../../../shared/api/workspaces';
import { T } from '../../../shared/glossary';
import { FileIcon, Person, Time } from '../../components/ui';
import { plural } from '../../format';

export function FilesTab({ files }: { files: WorkspaceFile[] }): ReactElement {
  return (
    <div className="card">
      <div className="list">
        {files.map((file) => (
          <FileRow key={file.id} file={file} />
        ))}
      </div>
    </div>
  );
}

function FileRow({ file }: { file: WorkspaceFile }): ReactElement {
  return (
    <Link
      to={`/f/${file.id}`}
      className="list-item"
      style={{ color: 'inherit', textDecoration: 'none' }}
      data-testid="file-row"
    >
      <FileIcon kind={file.kind} />
      <div className="grow">
        <div className="bold">{file.name}</div>
        <div className="small muted mt-sm">
          {T.main} · version {file.main.number} · updated <Time iso={file.main.createdAt} /> by{' '}
          <Person id={file.main.authorId} withAvatar={false} />
        </div>
      </div>
      <div className="row small muted" style={{ gap: 14 }}>
        {file.openRequests > 0 ? (
          <span className="tag ok">
            <GitPullRequest size={11} /> {plural(file.openRequests, 'open request')}
          </span>
        ) : null}
        {file.activeDrafts > 0 ? (
          <span className="tag">{plural(file.activeDrafts, 'active draft')}</span>
        ) : null}
      </div>
    </Link>
  );
}
