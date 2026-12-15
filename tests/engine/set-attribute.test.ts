/**
 * Setting an attribute in a start tag's text (common/xml.ts setAttribute):
 * given the attributes alone or the whole tag with its `>` or `/>`, an
 * attribute added goes inside the tag. Until the thirteenth review (A) a
 * whole tag got it after its `>`, as text.
 */
import { describe, expect, it } from 'vitest';
import { setAttribute } from '../../src/engine/common/xml';

describe('setAttribute', () => {
  it.each([
    [' a="1"', ' a="1" b="2"'],
    ['<x a="1">', '<x a="1" b="2">'],
    ['<x a="1"/>', '<x a="1" b="2"/>'],
    ['<x a="1" />', '<x a="1" b="2" />'],
    ['<p:x>', '<p:x b="2">'],
  ])('adds to %s', (text, wanted) => {
    expect(setAttribute(text, 'b', '2')).toBe(wanted);
  });

  it.each([
    ['<x a="1" b="9">', '<x a="1" b="2">'],
    [' b="9"/', ' b="2"/'],
  ])('replaces in %s', (text, wanted) => {
    expect(setAttribute(text, 'b', '2')).toBe(wanted);
  });

  it('removes from a whole tag, and leaves a tag without it as it is', () => {
    expect(setAttribute('<x a="1" b="9"/>', 'b', null)).toBe('<x a="1"/>');
    expect(setAttribute('<x a="1">', 'b', null)).toBe('<x a="1">');
  });
});
