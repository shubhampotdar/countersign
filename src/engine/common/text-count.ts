/**
 * The text a model holds, counted as the model is built (see `Limits.text`).
 * Counting happens where the text is made, so a file whose cells all show
 * one long shared string is stopped after as many copies as the limit allows,
 * not after all of them.
 */
import { checkLimit, type Limits } from './limits';

export class TextCount {
  private used = 0;

  constructor(private readonly limits: Limits) {}

  add(text: string | undefined): void {
    if (!text) return;
    this.used += text.length;
    checkLimit(this.limits, 'text', this.used);
  }
}
