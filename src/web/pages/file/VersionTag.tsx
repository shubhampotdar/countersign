import type { ReactElement } from 'react';
import { Lock, Tag } from 'lucide-react';
import type { VersionView } from '../../../shared/api/records';

/** A version's name: a padlock when it is locked, a tag otherwise; nothing when unnamed. */
export function VersionTag({ version }: { version: VersionView }): ReactElement | null {
  if (!version.tag) return null;
  if (version.locked) {
    return (
      <span className="lock-tag">
        <Lock size={10} /> {version.tag}
      </span>
    );
  }
  return (
    <span className="tag release">
      <Tag size={10} /> {version.tag}
    </span>
  );
}
