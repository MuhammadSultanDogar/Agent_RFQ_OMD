import { randomBytes } from "node:crypto";

/** 32 bytes, encoded so the id is safe inside a URL and not practical to guess. */
export function newItemId() {
  return randomBytes(32).toString("base64url");
}

/**
 * One process only. A second server, or a restart, cannot see these items.
 * Swap this for a shared store with the same put and get methods.
 */
export function createMemoryItemStore({ ttlMs, now = () => Date.now(), createId = newItemId } = {}) {
  if (!Number.isFinite(ttlMs) || ttlMs <= 0) throw new Error("Item lifetime must be a positive number of milliseconds.");
  const items = new Map();

  function purge(at) {
    for (const [id, item] of items) {
      if (item.expiresAt <= at) items.delete(id);
    }
  }

  return {
    async put(value) {
      const at = now();
      purge(at);
      const id = createId();
      const expiresAt = at + ttlMs;
      items.set(id, { value, expiresAt });
      return { id, expiresAt };
    },
    async get(id) {
      const at = now();
      const item = items.get(id);
      if (!item || item.expiresAt <= at) {
        if (item) items.delete(id);
        return null;
      }
      return item.value;
    },
    purge() {
      purge(now());
    },
  };
}
