/** The change-control record for one change request, printable, with a JSON download. */
import type { ReactElement } from 'react';
import { Link, useParams } from 'react-router-dom';
import { ArrowLeft, Download, Printer } from 'lucide-react';
import type { ChangeRequestPageData, EvidencePack } from '../../../shared/api-types';
import { useApi } from '../../api/hooks';
import { PageState } from '../../components/states';
import { useCrumbs } from '../../crumbs';
import { ExactFiles, Versions } from './Files';
import { Head } from './Head';
import { AuditTrail, MergeDetails } from './MergeRecord';
import { Section } from './parts';
import { Checks, Conflicts, Reviews } from './Reviews';
import { OutputImpact, WhatChanged } from './WhatChanged';

/** The sections in order; the impact section is there only for workbooks with key outputs. */
function sections(pack: EvidencePack): { title: string; body: ReactElement }[] {
  const cr = pack.changeRequest;
  return [
    {
      title: 'Stated reason',
      body: (
        <p className="ev-p">
          {cr.reason ?? <span className="muted">No description was given.</span>}
        </p>
      ),
    },
    { title: 'Exact files', body: <ExactFiles hashes={pack.fileHashes} /> },
    { title: 'What changed', body: <WhatChanged changed={pack.whatChanged} /> },
    ...(pack.keyOutputImpact
      ? [
          {
            title: 'Impact on key outputs',
            body: <OutputImpact impact={pack.keyOutputImpact} />,
          },
        ]
      : []),
    { title: 'Who authored each version', body: <Versions versions={pack.versions} /> },
    { title: 'Reviews and approvals', body: <Reviews pack={pack} /> },
    { title: 'Checks', body: <Checks checks={pack.checks} /> },
    {
      title: 'Conflicts and decisions',
      body: <Conflicts conflicts={pack.conflicts} status={cr.status} />,
    },
    {
      title: 'Merge and self-check',
      body: pack.merge ? (
        <MergeDetails merge={pack.merge} />
      ) : (
        <p className="ev-p muted">Not merged yet.</p>
      ),
    },
    { title: 'Audit trail', body: <AuditTrail pack={pack} /> },
  ];
}

export function EvidencePage(): ReactElement {
  const { id } = useParams();
  const { data: pack, error, reload } = useApi<EvidencePack>(`/change-requests/${id}/evidence`);
  // the pack names the workspace for its readers; the link to it needs the request's record
  const { data: record } = useApi<ChangeRequestPageData>(`/change-requests/${id}`);
  useCrumbs(
    pack
      ? [
          {
            label: pack.changeRequest.workspace,
            to: record ? `/w/${record.workspace.id}` : undefined,
          },
          { label: `Change request #${pack.changeRequest.number}`, to: `/cr/${id}` },
          { label: 'Evidence pack' },
        ]
      : null,
  );
  if (!pack) return <PageState error={error} onRetry={reload} label="Assembling the record…" />;
  return (
    <div className="page" style={{ maxWidth: 1000 }}>
      <div className="row no-print mb">
        <Link to={`/cr/${id}`} className="btn sm">
          <ArrowLeft size={13} /> Back to the change request
        </Link>
        <span className="grow" />
        <a
          className="btn sm"
          href={`/api/change-requests/${id}/evidence?download=1`}
          data-testid="evidence-json"
        >
          <Download size={13} /> Download JSON
        </a>
        <button type="button" className="btn sm primary" onClick={() => window.print()}>
          <Printer size={13} /> Print or save as PDF
        </button>
      </div>
      <div className="card ev" data-testid="evidence">
        <Head pack={pack} cr={pack.changeRequest} />
        {sections(pack).map((section, index) => (
          <Section key={section.title} number={index + 1} title={section.title}>
            {section.body}
          </Section>
        ))}
      </div>
    </div>
  );
}
