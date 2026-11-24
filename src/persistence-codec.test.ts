import { test } from "node:test";
import assert from "node:assert/strict";
import {
  PersistenceLike,
  wrapLibSecretPersistence,
} from "./persistence-codec.js";

function makeMemoryPersistence(opts: { failOnBackslashQuote?: boolean } = {}) {
  let stored: string | null = null;
  const calls: string[] = [];
  const inner: PersistenceLike = {
    save: async (contents: string) => {
      calls.push("save");
      stored = contents;
    },
    load: async () => {
      calls.push("load");
      if (stored && opts.failOnBackslashQuote && stored.includes('\\"')) {
        return "";
      }
      return stored;
    },
    delete: async () => {
      calls.push("delete");
      stored = null;
      return true;
    },
    reloadNecessary: async (lastSync: number) => {
      calls.push(`reloadNecessary:${lastSync}`);
      return true;
    },
    getFilePath: () => "/tmp/msal-cache.json",
    getLogger: () => ({ info: () => undefined }),
    verifyPersistence: async () => true,
    createForPersistenceValidation: async () => inner,
  };
  return { inner, getRaw: () => stored, setRaw: (v: string | null) => (stored = v), calls };
}

test("wrapLibSecretPersistence: encodes nested-quote MSAL JSON as base64 and round-trips", async () => {
  const mem = makeMemoryPersistence({ failOnBackslashQuote: true });
  const wrapped = wrapLibSecretPersistence(mem.inner);

  const msalLike = JSON.stringify({
    Account: {
      acct1: {
        username: "operator@example.org",
        tenantProfiles: [
          JSON.stringify({ tenantId: "example-tenant", isHomeTenant: true }),
        ],
      },
    },
    note: "UTF-8 — café",
  });
  assert.ok(msalLike.includes('\\"'));

  await wrapped.save(msalLike);
  const rawStored = mem.getRaw();
  assert.ok(rawStored !== null);
  assert.ok(rawStored.startsWith("b64:"));
  assert.ok(!rawStored.includes("\\"));
  assert.ok(!rawStored.includes('"'));

  const loaded = await wrapped.load();
  assert.equal(loaded, msalLike);
});

test("wrapLibSecretPersistence: stays backwards-compatible with legacy raw JSON", async () => {
  const mem = makeMemoryPersistence();
  const wrapped = wrapLibSecretPersistence(mem.inner);
  const legacy = '{"Account":{}}';
  mem.setRaw(legacy);
  assert.equal(await wrapped.load(), legacy);
});

test("wrapLibSecretPersistence: normalises null and empty string loads to null", async () => {
  const mem = makeMemoryPersistence();
  const wrapped = wrapLibSecretPersistence(mem.inner);
  assert.equal(await wrapped.load(), null);
  mem.setRaw("");
  assert.equal(await wrapped.load(), null);
});

test("wrapLibSecretPersistence: delegates lifecycle methods cleanly", async () => {
  const mem = makeMemoryPersistence();
  const wrapped = wrapLibSecretPersistence(mem.inner);
  assert.equal(wrapped.getFilePath(), "/tmp/msal-cache.json");
  assert.equal(await wrapped.reloadNecessary(42), true);
  assert.equal(await wrapped.verifyPersistence(), true);
  assert.equal(await wrapped.delete(), true);
  assert.ok(mem.calls.includes("reloadNecessary:42"));
  assert.ok(mem.calls.includes("delete"));
});
