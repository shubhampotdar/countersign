/**
 * Editing a draft in the browser: cells and rows of a workbook, or the
 * wording of a document's paragraphs. Saving sends the edits to the server,
 * which applies them to the file and adds a new draft version.
 */
import { useState, type ReactElement } from 'react';
import { useParams } from 'react-router-dom';
import { getDraft } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import { viewVersion } from '../../../shared/api/versions';
import { T } from '../../../shared/glossary';
import { refusal } from '../../access';
import { useApi } from '../../api/hooks';
import { ErrorState, PageState, ReloadFailed } from '../../components/states';
import { useCrumbs } from '../../crumbs';
import { KnownPeople } from '../../people';
import { DocEditor } from './DocEditor';
import { EditedInAnotherTab } from './EditedInAnotherTab';
import { EditingRefused } from './EditingRefused';
import { KeptForClosedDraft } from './closed-draft-edits';
import { readKeptEdits } from './kept-edits';
import { SheetEditor } from './SheetEditor';

export function EditorPage(): ReactElement {
  const { id } = useParams();
  const { data: draft, error, reload } = useApi(getDraft, id ? { params: { id } } : null);
  /** a save that went through while more was typed: the version it made, which the editor reopens on */
  const [savedAs, setSavedAs] = useState<VersionView | null>(null);
  const savedWithMore = (made: VersionView): void => {
    setSavedAs(made);
    // the draft's newest version is now the one the save made
    reload();
  };
  // with edits kept, the version they were made on: a newer one arriving (the page loaded again)
  // is offered, never swapped in under them; with none, the draft's newest
  const kept = draft ? readKeptEdits(draft.draft.id, draft.file.kind) : null;
  const shown = kept?.openedOn ?? draft?.head.id;
  const {
    data: view,
    error: viewError,
    reload: reloadView,
  } = useApi(viewVersion, shown === undefined ? null : { params: { id: shown } });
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
  // someone whose save the server would refuse is told why before editing, not after
  const refused = refusal(draft.access, 'contribute');
  if (refused) return <EditingRefused draftId={draft.draft.id} reason={refused} />;
  if (!view) return <PageState error={viewError} onRetry={reloadView} />;
  if (draft.draft.status !== 'active') {
    return (
      <div className="page">
        <ErrorState error="This draft is no longer active." />
        {/* edits kept for it can no longer be saved here: said, never left out of reach */}
        <KeptForClosedDraft
          draftId={draft.draft.id}
          draftName={draft.draft.name}
          kind={draft.file.kind}
        />
      </div>
    );
  }
  // a save that went through while more was typed says itself why edits are here
  const savedNow = savedAs !== null && savedAs.id === view.version.id;
  // a failed reload must never take the editor, and the edits in it, off the screen; the
  // draft's people name whoever saved a newer version
  return (
    <KnownPeople users={draft.users}>
      <ReloadFailed error={error ?? viewError} onRetry={error ? reload : reloadView} />
      <EditedInAnotherTab draftId={draft.draft.id} />
      {savedAs && savedNow ? (
        <output className="banner ok mb" data-testid="save-done-since">
          Your save went through as version {savedAs.number}. What you typed since it was sent is
          here and is not saved yet: save it when you are ready.
        </output>
      ) : null}
      {/* a new version shown is a new editor, starting from the edits kept for it */}
      {view.kind === 'xlsx' ? (
        <SheetEditor
          key={view.version.id}
          draft={draft}
          version={view.version}
          model={view.model}
          onSavedWithMore={savedWithMore}
          onNotMade={reload}
          sayKept={!savedNow}
        />
      ) : (
        <DocEditor
          key={view.version.id}
          draft={draft}
          version={view.version}
          model={view.model}
          onSavedWithMore={savedWithMore}
          onNotMade={reload}
          sayKept={!savedNow}
        />
      )}
    </KnownPeople>
  );
}
