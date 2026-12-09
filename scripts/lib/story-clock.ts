/**
 * The seed's clock. Records get the time the story says they happened, and so do the files:
 * while the clock is pinned, `new Date()` and `Date.now()` return the story time, so the dates
 * that ExcelJS, docx and JSZip write into each file (document properties, zip entry times) are
 * the same on every run. The files' SHA-256 are then the same too, which keeps the version stamps
 * in the committed examples/ valid for every freshly seeded database.
 */
export class StoryClock {
  private time: Date;
  private readonly realDate = globalThis.Date;

  constructor(start: string) {
    this.time = new Date(start);
  }

  /** Move the story on to `iso`. */
  at(iso: string): void {
    this.time = new this.realDate(iso);
  }

  now(): Date {
    return new this.realDate(this.time.getTime());
  }

  /** Make the global `Date` read the story time until `release` is called. */
  pin(): void {
    const read = (): number => this.time.getTime();
    const RealDate = this.realDate;
    globalThis.Date = new Proxy(RealDate, {
      // `new Date()` with no arguments is the only form that reads the clock
      construct: (target, args: unknown[], newTarget) =>
        Reflect.construct(target, args.length > 0 ? args : [read()], newTarget),
      // `Date()` called as a function returns the current time as a string
      apply: () => new RealDate(read()).toString(),
      get: (target, prop, receiver) =>
        prop === 'now' ? read : Reflect.get(target, prop, receiver),
    });
  }

  release(): void {
    globalThis.Date = this.realDate;
  }
}
