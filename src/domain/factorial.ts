/**
 * Memoized factorial sequence: each n! is computed once, from (n - 1)!, and then reused.
 * BigInt keeps every result exact, far beyond what a double can represent.
 */
export class FactorialSequence {
  private readonly factorials: bigint[] = [1n]; // 0! = 1

  /** How many factorials have been computed so far (0! included). */
  get size(): number {
    return this.factorials.length;
  }

  /** Returns [0!, 1!, …, n!]. Only the factorials not computed before are calculated. */
  upTo(n: number): bigint[] {
    if (!Number.isSafeInteger(n) || n < 0) {
      throw new RangeError(`n must be a non-negative integer, got ${n}.`);
    }
    for (let i = this.factorials.length; i <= n; i++) {
      this.factorials.push(this.factorials[i - 1] * BigInt(i));
    }
    return this.factorials.slice(0, n + 1);
  }
}
