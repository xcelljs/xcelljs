/**
 * A sheet's rows by number, in the order they were stored, which also
 * knows the last of them. Appending a row asks for the last one every
 * time, so finding it must not walk the sheet.
 */
export class RowMap<T> extends Map<number, T> {
  /** No row stored is past this one; it may itself be gone by now. */
  #reach = 0;

  /** The highest row number stored, or 0 where none is. */
  get last(): number {
    // Rows taken off the end leave the mark behind. It walks back over the
    // gap or over the rows, whichever is shorter: one row at the top of a
    // sheet may be all that is left above a million empty ones.
    for (let steps = this.size; !this.has(this.#reach); steps--) {
      if (steps === 0) {
        this.#reach = 0;
        for (const row of this.keys()) if (row > this.#reach) this.#reach = row;
        break;
      }
      this.#reach--;
    }
    return this.#reach;
  }

  override set(row: number, record: T): this {
    if (row > this.#reach) this.#reach = row;
    return super.set(row, record);
  }

  override clear(): void {
    super.clear();
    this.#reach = 0;
  }
}
