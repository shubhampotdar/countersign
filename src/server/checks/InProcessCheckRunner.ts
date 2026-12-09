import { engineFor, type FileKind, type ModelOf } from '../../engine';
import type { CheckJob, CheckJobResult, CheckRunner } from './CheckRunner';

export type ModelLoader = <K extends FileKind>(kind: K, blob: string) => Promise<ModelOf<K>>;

/** Runs checks inside the app server process. Fine for small deterministic rules. */
export class InProcessCheckRunner implements CheckRunner {
  readonly name = 'In-process runner';

  constructor(private readonly loadModel: ModelLoader) {}

  run(job: CheckJob): Promise<CheckJobResult[]> {
    return this.runFor(job.kind, job);
  }

  private async runFor<K extends FileKind>(kind: K, job: CheckJob): Promise<CheckJobResult[]> {
    const engine = engineFor(kind);
    const [base, head] = await Promise.all([
      this.loadModel(kind, job.baseBlob),
      this.loadModel(kind, job.headBlob),
    ]);
    const diff = engine.diff(base, head);
    return engine.checks.map((check) => {
      try {
        return {
          key: check.key,
          name: check.name,
          outcome: check.run({ kind, base, head, diff }),
        };
      } catch (error) {
        // a check that throws is reported as a failed check, not as a server error
        return {
          key: check.key,
          name: check.name,
          outcome: {
            status: 'failed' as const,
            summary: `Check crashed: ${error instanceof Error ? error.message : String(error)}`,
            findings: [],
          },
        };
      }
    });
  }
}
