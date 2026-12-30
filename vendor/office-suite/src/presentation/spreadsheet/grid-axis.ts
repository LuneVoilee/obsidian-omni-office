/** Sparse prefix sums avoid allocating one offset per row in tall worksheets. */
export class GridAxis {
  private changes: { index: number; extra: number }[] = [];

  constructor(readonly count: number, private size: number, overrides: Record<number, number>) {
    let extra = 0;
    for (const index of Object.keys(overrides).map(Number).sort((a, b) => a - b)) {
      if (index < 0 || index >= count || !overrides[index]) continue;
      extra += overrides[index] - size;
      this.changes.push({ index, extra });
    }
  }

  offset(index: number): number {
    let lo = 0, hi = this.changes.length;
    while (lo < hi) {
      const mid = Math.floor((lo + hi) / 2);
      if (this.changes[mid].index < index) lo = mid + 1;
      else hi = mid;
    }
    return index * this.size + (this.changes[lo - 1]?.extra ?? 0);
  }

  at(pixel: number): number {
    let lo = 0, hi = this.count;
    while (lo + 1 < hi) {
      const mid = Math.floor((lo + hi) / 2);
      if (this.offset(mid) <= pixel) lo = mid;
      else hi = mid;
    }
    return lo;
  }
}
