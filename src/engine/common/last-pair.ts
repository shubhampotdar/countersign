/**
 * Remembers what `make` returned for the last pair of models it was given,
 * and returns that again while it is asked about the same pair.
 *
 * Following a page of comments from one version to another asks the same
 * question of the same two models once per comment; aligning two files at
 * the limits takes seconds, so it is done once for the pair. Models are
 * never changed once parsed, so the value cannot go stale. Only one pair is
 * kept, and only weakly: it costs no more memory than one alignment, and
 * none once the models are gone.
 */
export function lastPair<A extends object, B extends object, V>(
  make: (a: A, b: B) => V,
): (a: A, b: B) => V {
  let last: { a: WeakRef<A>; b: WeakRef<B>; value: V } | undefined;
  return (a, b) => {
    if (last && last.a.deref() === a && last.b.deref() === b) return last.value;
    const value = make(a, b);
    last = { a: new WeakRef(a), b: new WeakRef(b), value };
    return value;
  };
}
