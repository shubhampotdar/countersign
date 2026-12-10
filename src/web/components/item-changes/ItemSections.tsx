/** The item changes of a diff, one section per kind with its count; nothing when there are none. */
import type { ReactElement } from 'react';
import { ItemRow } from './ItemRow';
import type { ItemChange, ItemSection } from './item-kinds';

export function ItemSections({
  sections,
  onPlace,
}: {
  sections: ItemSection[];
  onPlace?: (item: ItemChange) => void;
}): ReactElement | null {
  if (sections.length === 0) return null;
  return (
    <div className="col" style={{ gap: 10 }} data-testid="item-sections">
      {sections.map((section) => (
        <section key={section.kind} className="card" aria-labelledby={`items-${section.kind}`}>
          <div className="card-h">
            <h3 id={`items-${section.kind}`} className="grow">
              {section.title} ({section.items.length})
            </h3>
          </div>
          <div className="list">
            {section.items.map((item) => (
              <ItemRow key={item.key} item={item} onPlace={onPlace} />
            ))}
          </div>
        </section>
      ))}
    </div>
  );
}
