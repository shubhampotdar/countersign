/** Bringing a cell into view inside a scrolling grid, past its sticky column headers and row numbers. */

function stickyEdges(container: HTMLElement): { left: number; top: number } {
  return {
    left: container.querySelector<HTMLElement>('tbody th.rh')?.getBoundingClientRect().width ?? 0,
    top: container.querySelector<HTMLElement>('thead')?.getBoundingClientRect().height ?? 0,
  };
}

/**
 * Bring el into view inside a scrolling container without scrolling the page.
 * An axis on which the element is already fully visible (outside the sticky
 * column headers and row numbers) is left alone; horizontally the view lands
 * on a clean column edge, so no column is left half under the row numbers.
 */
export function scrollWithin(container: HTMLElement, el: HTMLElement): void {
  const box = container.getBoundingClientRect();
  const target = el.getBoundingClientRect();
  const { left: stickyLeft, top: stickyTop } = stickyEdges(container);
  const viewWidth = container.clientWidth;
  const viewHeight = container.clientHeight;
  let top = container.scrollTop;
  let left = container.scrollLeft;
  if (target.top < box.top + stickyTop || target.bottom > box.top + viewHeight) {
    top = container.scrollTop + (target.top - box.top) - viewHeight / 2 + target.height / 2;
  }
  if (target.left < box.left + stickyLeft || target.right > box.left + viewWidth) {
    const cellLeft = target.left - box.left + container.scrollLeft;
    const cellRight = cellLeft + target.width;
    // column edges, as scroll positions that put that column right after the row numbers
    const edges = [...container.querySelectorAll<HTMLElement>('thead th:not(.corner):not(.gap)')]
      .map((th) => th.offsetLeft - stickyLeft)
      .filter((edge) => edge >= 0);
    if (target.left < box.left + stickyLeft) left = cellLeft - stickyLeft;
    else left = edges.find((edge) => edge >= cellRight - viewWidth) ?? cellLeft - stickyLeft;
    left = Math.max(0, Math.min(left, cellLeft - stickyLeft));
  }
  if (top !== container.scrollTop || left !== container.scrollLeft) {
    container.scrollTo({ top: Math.max(0, top), left, behavior: 'smooth' });
  }
}

/**
 * Scroll just far enough to show el, as a spreadsheet does when the arrow keys move past the
 * edge of the view; nothing moves while el is already fully visible.
 */
export function revealCell(container: HTMLElement, el: HTMLElement): void {
  const box = container.getBoundingClientRect();
  const target = el.getBoundingClientRect();
  const sticky = stickyEdges(container);
  let { scrollTop: top, scrollLeft: left } = container;
  if (target.top < box.top + sticky.top) top -= box.top + sticky.top - target.top;
  else if (target.bottom > box.top + container.clientHeight) {
    top += target.bottom - (box.top + container.clientHeight);
  }
  if (target.left < box.left + sticky.left) left -= box.left + sticky.left - target.left;
  else if (target.right > box.left + container.clientWidth) {
    left += target.right - (box.left + container.clientWidth);
  }
  if (top !== container.scrollTop || left !== container.scrollLeft) {
    container.scrollTo({ top, left });
  }
}
