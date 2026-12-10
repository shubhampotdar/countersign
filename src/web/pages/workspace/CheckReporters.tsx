/**
 * For each required check, whose reports count: anyone's but the change request's author's (the
 * default), or one owner's or editor's alone, best an account made for the system that reports.
 * A report from anyone else is still shown on the change request, as not counting.
 */
import { useId, type ReactElement } from 'react';
import { listMembers } from '../../../shared/api/members';
import { usePages } from '../../api/usePages';
import { MoreButton } from '../../components/MoreButton';
import type { FieldErrors } from '../../identity/form';
import { nameOf, usePeople } from '../../people';
import { CONTRIBUTING_ROLES } from './settings/roles';

/** The server's field for a check's reporter: `requiredCheckReporters.<name>`. */
export function reporterField(check: string): string {
  return `requiredCheckReporters.${check}`;
}

interface Reporter {
  id: string;
  name: string;
}

function ReporterRow({
  check,
  chosen,
  reporters,
  error,
  onChange,
}: {
  check: string;
  chosen: string;
  reporters: readonly Reporter[];
  error: string | undefined;
  onChange: (userId: string) => void;
}): ReactElement {
  const errorId = useId();
  return (
    <div className="col" style={{ gap: 2 }}>
      <div className="row" style={{ flexWrap: 'wrap', gap: 8 }}>
        <span className="mono">{check}</span>
        <select
          className="select"
          style={{ width: 260 }}
          value={chosen}
          onChange={(e) => onChange(e.target.value)}
          aria-label={`Whose reports count for ${check}`}
          aria-invalid={error ? true : undefined}
          aria-describedby={error ? errorId : undefined}
        >
          <option value="">Anyone but the author</option>
          {reporters.map((person) => (
            <option key={person.id} value={person.id}>
              {person.name}
            </option>
          ))}
        </select>
      </div>
      {error ? (
        <span className="field-error" id={errorId}>
          {error}
        </span>
      ) : null}
    </div>
  );
}

export function CheckReporters({
  workspaceId,
  checks,
  chosen,
  errors,
  onChange,
}: {
  workspaceId: number;
  /** the required checks, as typed */
  checks: readonly string[];
  /** user id by check name; a check left out counts anyone's report but the author's */
  chosen: Readonly<Record<string, string>>;
  /** the server's refusals, by field */
  errors: FieldErrors;
  onChange: (check: string, userId: string) => void;
}): ReactElement | null {
  const personOf = usePeople();
  const members = usePages(listMembers, { params: { id: workspaceId } });
  if (checks.length === 0) return null;
  const reporters: Reporter[] = (members.items ?? [])
    .filter((member) => CONTRIBUTING_ROLES.has(member.role))
    .map((member) => member.user);
  // whoever is chosen is shown before the members arrive; once all are here, someone set before
  // they lost the right to add versions is marked, so it can be changed
  const allHere = members.items !== null && !members.more;
  const missing = [...new Set(Object.values(chosen))].filter(
    (id) => id && !reporters.some((person) => person.id === id),
  );
  for (const id of missing) {
    const name = nameOf(personOf(id));
    reporters.push({ id, name: allHere ? `${name} (may no longer report)` : name });
  }
  return (
    <div className="col" style={{ gap: 6 }}>
      <div className="small bold">Whose reports count</div>
      {checks.map((check) => (
        <ReporterRow
          key={check}
          check={check}
          chosen={chosen[check] ?? ''}
          reporters={reporters}
          error={errors[reporterField(check)]}
          onChange={(userId) => onChange(check, userId)}
        />
      ))}
      <MoreButton
        more={members.more}
        busy={members.loadingMore}
        error={members.error}
        label="Show more people"
      />
    </div>
  );
}
