import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { GitCompare, Lock } from 'lucide-react';
import type { FilePageData } from '../../../shared/api-types';
import { T } from '../../../shared/glossary';
import { Person, Time } from '../../components/ui';

/** Locked versions other than the current one, each a click away from "what changed since". */
export function LockedVersions({ data }: { data: FilePageData }): ReactElement | null {
  const locked = data.versions.filter((v) => v.locked && v.id !== data.main.id);
  if (locked.length === 0) return null;
  return (
    <div className="card mb" data-testid="locked-versions">
      <div className="list">
        {locked.map((v) => (
          <div key={v.id} className="list-item">
            <span className="lock-tag">
              <Lock size={11} /> {v.tag}
            </span>
            <span className="small muted grow">
              {T.main} version {v.number} · locked {v.locked_at ? <Time iso={v.locked_at} /> : null}{' '}
              by {v.locked_by ? <Person id={v.locked_by} withAvatar={false} /> : null}
            </span>
            <Link
              className="btn sm primary"
              to={`/f/${data.file.id}/since/${v.id}`}
              data-testid={`since-${v.id}`}
            >
              <GitCompare size={13} /> What changed since {v.tag}
            </Link>
          </div>
        ))}
      </div>
    </div>
  );
}
