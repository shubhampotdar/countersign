/** The change-control record for one change request, printable, with a JSON download. */
import type { ReactElement } from 'react';
import { Link, useParams } from 'react-router-dom';
import { ArrowLeft, Download, Printer } from 'lucide-react';
import { getEvidence, type EvidencePack } from '../../../shared/api/evidence';
import { useApi } from '../../api/hooks';
import { PageState } from '../../components/states';
import { useCrumbs } from '../../crumbs';
import { ExactFiles, Versions } from './Files';
import { Head } from './Head';
import { AuditTrail, MergeDetails } from './MergeRecord';
import { Section } from './parts';
import { Checks, Reviews } from './Reviews';
import { Conflicts } from './Conflicts';
import { CutLists } from './cut';
import { listIn, MoreEntriesProvider, useMoreEntries } from './more-entries';
import { download } from '../../api/call';
import { DownloadButton } from '../../components/DownloadButton';
import { OutputImpact, WhatChanged } from './WhatChanged';

/** How many entries the pack holds in the list at `path` ("whatChanged.cells", "checks[0].findings"). */
function shownAt(pack: EvidencePack, path: string): number {
  return listIn(pack, path)?.length ?? 0;
}

/** The sections in order; the impact section is there only for workbooks with key outputs. */
function sections(pack: EvidencePack, requestId: string): { title: string; body: ReactElement }[] {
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
    { title: 'What changed', body: <WhatChanged changed={pack.whatChanged} cut={pack.cut} /> },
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
      body: (
        <Conflicts
          conflicts={pack.conflicts}
          status={cr.status}
          cut={pack.cut}
          requestId={requestId}
        />
      ),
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
  const asked = id ? { params: { id } } : null;
  const { data: served, error, reload } = useApi(getEvidence, asked);
  // with what was fetched of the lists the pack cut, read to their end on asking
  const { shown: pack, more } = useMoreEntries(id ?? '', served);
  useCrumbs(
    pack
      ? [
          {
            label: pack.changeRequest.workspace,
            to: `/w/${pack.changeRequest.workspaceId}`,
          },
          { label: `Change request #${pack.changeRequest.number}`, to: `/cr/${id}` },
          { label: 'Evidence pack' },
        ]
      : null,
  );
  if (!pack || !asked) {
    return <PageState error={error} onRetry={reload} label="Assembling the record…" />;
  }
  return (
    <div className="page" style={{ maxWidth: 1000 }}>
      <div className="row no-print mb">
        <Link to={`/cr/${id}`} className="btn sm">
          <ArrowLeft size={13} /> Back to the change request
        </Link>
        <span className="grow" />
        <DownloadButton
          className="btn sm"
          testId="evidence-json"
          label={`Download JSON: evidence pack for change request #${id}`}
          get={() =>
            download(getEvidence, { ...asked, query: { download: '1' } }, `evidence-${id}.json`)
          }
        >
          <Download size={13} /> Download JSON
        </DownloadButton>
        <button type="button" className="btn sm primary" onClick={() => window.print()}>
          <Printer size={13} /> Print or save as PDF
        </button>
      </div>
      <MoreEntriesProvider more={more}>
        <div className="card ev" data-testid="evidence">
          <Head pack={pack} cr={pack.changeRequest} />
          <CutLists cut={pack.cut} shownOf={(path) => shownAt(pack, path)} />
          {sections(pack, asked.params.id).map((section, index) => (
            <Section key={section.title} number={index + 1} title={section.title}>
              {section.body}
            </Section>
          ))}
        </div>
      </MoreEntriesProvider>
    </div>
  );
}
