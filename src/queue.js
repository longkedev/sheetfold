// A tiny async queue so a synchronous zip parser can feed an async generator with backpressure.

const LOW_WATER = 200;

export class AsyncQueue {
  constructor(highWater = 2000) {
    this.highWater = highWater;
    this.buffer = [];
    this.waiters = [];
    this.drainWaiters = [];
    this.closed = false;
    this.error = null;
  }

  push(value) {
    if (this.closed) return;
    this.buffer.push(value);
    if (this.buffer.length === 1) this.#wakeReader();
  }

  #wakeReader() {
    const waiter = this.waiters.shift();
    if (!waiter) return;
    const value = this.buffer.shift();
    if (value !== undefined) waiter.resolve({ value, done: false });
    if (this.buffer.length <= LOW_WATER) this.#wakeDrain();
  }

  #wakeDrain() {
    const waiters = this.drainWaiters;
    this.drainWaiters = [];
    for (const resolve of waiters) resolve();
  }

  close() {
    this.closed = true;
    this.#wakeDrain();
    while (this.waiters.length && this.buffer.length) this.#wakeReader();
    const waiters = this.waiters;
    this.waiters = [];
    for (const waiter of waiters) waiter.resolve({ value: undefined, done: true });
  }

  fail(err) {
    this.error = err;
    this.closed = true;
    this.#wakeDrain();
    const waiters = this.waiters;
    this.waiters = [];
    for (const waiter of waiters) waiter.reject(err);
  }

  /** Resolve when the consumer has caught up (or the queue is closed). */
  async drain() {
    if (this.closed || this.buffer.length <= this.highWater) return;
    await new Promise((resolve) => this.drainWaiters.push(resolve));
  }

  async *[Symbol.asyncIterator]() {
    for (;;) {
      if (this.buffer.length) {
        const value = this.buffer.shift();
        if (this.buffer.length <= LOW_WATER) this.#wakeDrain();
        yield value;
        continue;
      }
      if (this.error) throw this.error;
      if (this.closed) return;
      const next = await new Promise((resolve, reject) => this.waiters.push({ resolve, reject }));
      if (this.error) throw this.error;
      if (next.done) return;
      yield next.value;
    }
  }
}
