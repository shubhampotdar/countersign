/** Read-only view of one version (a workbook or a document), with "last changed by" for versions on Main. */
import type { ReactElement } from 'react';
import type { VersionModel } from '../../../shared/api/versions';
import { useApi } from '../../api/hooks';
import { ErrorState, Loading } from '../states';
import type { OutputMarker } from './CellDetails';
import { DocPreview } from './DocPreview';
import type { NewKeyOutput } from './preview';
import { WorkbookPreview } from './WorkbookPreview';

export function VersionPreview({
  versionId,
  fileId,
  blame,
  onMakeOutput,
  outputs,
}: {
  versionId: number;
  fileId: number;
  blame: boolean;
  /** offer "make this a key output" for the selected cell; resolves to whether it was made */
  onMakeOutput?: (output: NewKeyOutput) => Promise<boolean>;
  outputs?: OutputMarker[];
}): ReactElement {
  const { data, error, reload } = useApi<VersionModel>(`/versions/${versionId}/view`);
  if (error) return <ErrorState error={error} onRetry={reload} />;
  if (!data) return <Loading />;
  if (data.kind === 'docx') {
    return <DocPreview model={data.model} versionId={versionId} fileId={fileId} blame={blame} />;
  }
  return (
    <WorkbookPreview
      model={data.model}
      versionId={versionId}
      fileId={fileId}
      blame={blame}
      onMakeOutput={onMakeOutput}
      outputs={outputs}
    />
  );
}
