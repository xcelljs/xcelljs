/**
 * Hands out relationship ids for one part's `.rels`. Every kind of target a
 * sheet relates to (hyperlinks, tables) shares one allocator, so new ids never
 * collide; an id is never handed out twice, even after its relationship is
 * removed, since an earlier write may already have put it in the package.
 */
export class RelationshipIds {
  private readonly taken: Set<string>;
  private next = 1;

  constructor(existing: Iterable<string> = []) {
    this.taken = new Set(existing);
  }

  allocate(): string {
    while (this.taken.has(`rId${this.next}`)) this.next++;
    const id = `rId${this.next}`;
    this.taken.add(id);
    return id;
  }
}
