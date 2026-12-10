/**
 * Editing a draft in the browser: cells and rows of a workbook, or the
 * wording of a document's paragraphs. Saving sends the edits to the server,
 * which applies them to the file and adds a new draft version.
 */
import type { ReactElement } from 'react';
import { useParams } from 'react-router-dom';
import type { DraftPageData } from '../../../shared/api/drafts';
import type { VersionModel } from '../../../shared/api/versions';
import { T } from '../../../shared/glossary';
import { useApi } from '../../api/hooks';
import { ErrorState, PageState, ReloadFailed } from '../../components/states';
import { useCrumbs } from '../../crumbs';
import { DocEditor } from './DocEditor';
import { SheetEditor } from './SheetEditor';

export function EditorPage(): ReactElement {
  const { id } = useParams();
  const { data: draft, error, reload } = useApi<DraftPageData>(`/drafts/${id}`);
  const {
    data: view,
    error: viewError,
    reload: reloadView,
  } = useApi<VersionModel>(draft ? `/versions/${draft.head.id}/view` : null);
  useCrumbs(
    draft
      ? [
          { label: draft.workspace.name, to: `/w/${draft.workspace.id}` },
          { label: draft.file.name, to: `/f/${draft.file.id}` },
          { label: `${T.draft}: ${draft.draft.name}`, to: `/d/${draft.draft.id}` },
          { label: 'Edit' },
        ]
      : null,
  );
  if (!draft) return <PageState error={error} onRetry={reload} />;
  if (!view) return <PageState error={viewError} onRetry={reloadView} />;
  if (draft.draft.status !== 'active') {
    return (
      <div className="page">
        <ErrorState error="This draft is no longer active." />
      </div>
    );
  }
  // a failed reload must never take the editor, and the edits in it, off the screen
  return (
    <>
      <ReloadFailed error={error ?? viewError} onRetry={error ? reload : reloadView} />
      {view.kind === 'xlsx' ? (
        <SheetEditor draft={draft} model={view.model} />
      ) : (
        <DocEditor draft={draft} model={view.model} />
      )}
    </>
  );
}
