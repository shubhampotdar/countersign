/** The instance's settings: who may create a workspace. */
import { useState, type ReactElement } from 'react';
import {
  getInstanceSettings,
  updateInstanceSettings,
  type InstanceSettings,
} from '../../../shared/api/admin';
import { call } from '../../api/call';
import { useAction, useApi } from '../../api/hooks';
import { PageState } from '../../components/states';
import { useToast } from '../../toast';
import { BusyButton } from '../../components/BusyButton';

type Creation = InstanceSettings['workspaceCreation'];

const CREATION_WORDS: Record<Creation, string> = {
  anyone: 'Anyone signed in',
  admins: 'Administrators only',
};

function SettingsForm({
  saved,
  onSaved,
}: {
  saved: InstanceSettings;
  onSaved: () => void;
}): ReactElement {
  const toast = useToast();
  const [creation, setCreation] = useState<Creation>(saved.workspaceCreation);
  const { busy, failed, run } = useAction();
  const save = (): Promise<boolean> =>
    run(async () => {
      await call(updateInstanceSettings, { body: { workspaceCreation: creation } });
      toast('ok', 'Settings saved');
      onSaved();
    });
  return (
    <div className="card-b col" style={{ gap: 12 }}>
      <fieldset className="plain-fieldset col" style={{ gap: 6, padding: 0 }}>
        <legend className="bold">Who can create a workspace</legend>
        {(['anyone', 'admins'] as const).map((value) => (
          <label key={value} className="toggle">
            <input
              type="radio"
              name="workspace-creation"
              checked={creation === value}
              onChange={() => setCreation(value)}
            />{' '}
            {CREATION_WORDS[value]}
          </label>
        ))}
      </fieldset>
      <div>
        <BusyButton
          type="button"
          className="btn primary"
          busy={busy}
          failed={failed}
          onClick={() => void save()}
        >
          Save settings
        </BusyButton>
      </div>
    </div>
  );
}

export function InstanceSettingsSection(): ReactElement {
  const { data, error, reload } = useApi(getInstanceSettings, {});
  if (!data) return <PageState error={error} onRetry={reload} />;
  return <SettingsForm saved={data} onSaved={reload} />;
}
