import { engineFor } from '../../engine';
import type { CheckJob, CheckJobResult, CheckRunner } from './CheckRunner';

/** Runs checks inside the app server process. Fine for small deterministic rules. */
export class InProcessCheckRunner implements CheckRunner {
  readonly name = 'In-process runner';
  constructor(private readonly loadModel: (kind: CheckJob['kind'], blob: string) => Promise<unknown>) {}

  async run(job: CheckJob): Promise<CheckJobResult[]> {
    const engine = engineFor(job.kind);
    const [base, head] = await Promise.all([this.loadModel(job.kind, job.baseBlob), this.loadModel(job.kind, job.headBlob)]);
    const diff = engine.diff(base, head);
    return engine.checks.map((c) => {
      try {
        return { key: c.key, name: c.name, outcome: c.run({ kind: job.kind, base, head, diff }) };
      } catch (e) {
        return { key: c.key, name: c.name, outcome: { status: 'failed' as const, summary: `Check crashed: ${(e as Error).message}`, findings: [] } };
      }
    });
  }
}
