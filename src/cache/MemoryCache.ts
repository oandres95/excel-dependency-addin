export class MemoryCache<K, V> {
  private readonly values = new Map<K, V>();

  get(key: K): V | undefined {
    return this.values.get(key);
  }

  set(key: K, value: V): void {
    this.values.set(key, value);
  }

  has(key: K): boolean {
    return this.values.has(key);
  }

  clear(): void {
    this.values.clear();
  }
}

