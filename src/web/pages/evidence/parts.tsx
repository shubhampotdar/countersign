/** Pieces every section of the evidence pack uses: a person, a fingerprint, a numbered section. */
import type { ReactElement, ReactNode } from 'react';
import type { EvidencePack, EvidencePerson } from '../../../shared/api/evidence';

export type ChangeRequestFacts = EvidencePack['changeRequest'];
export type MergeFacts = NonNullable<EvidencePack['merge']>;
export type KeyOutputImpact = NonNullable<EvidencePack['keyOutputImpact']>;

export function who(person: EvidencePerson | null): string {
  return person ? `${person.name} (${person.title})` : '—';
}

export function Sha({ hash }: { hash: string | null | undefined }): ReactElement {
  if (!hash) return <span className="muted">—</span>;
  return (
    <code className="sha" title={hash}>
      {hash}
    </code>
  );
}

export function Section({
  number,
  title,
  children,
}: {
  number: number;
  title: string;
  children: ReactNode;
}): ReactElement {
  return (
    <section className="ev-section">
      <h2>
        <span className="ev-n">{number}</span>
        {title}
      </h2>
      {children}
    </section>
  );
}
