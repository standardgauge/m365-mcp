// A clock the tests move by hand.

export class ManualClock {
  private ms: number;

  constructor(start = '2026-12-01T08:00:00.000Z') {
    this.ms = Date.parse(start);
  }

  nowMs(): number {
    return this.ms;
  }

  now(): string {
    return new Date(this.ms).toISOString();
  }

  advance(seconds: number): void {
    this.ms += seconds * 1000;
  }
}
