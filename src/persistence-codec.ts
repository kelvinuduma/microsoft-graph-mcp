const B64_PREFIX = "b64:";

export interface PersistenceLike {
  save(contents: string): Promise<void>;
  load(): Promise<string | null>;
  delete(): Promise<boolean>;
  reloadNecessary(lastSync: number): Promise<boolean>;
  getFilePath(): string;
  getLogger(): any;
  verifyPersistence(): Promise<boolean>;
  createForPersistenceValidation(): Promise<any>;
}

/**
 * Wraps Linux LibSecretPersistence in base64 so MSAL cache JSON (which embeds
 * `\"` inside serialized `tenantProfiles`) avoids the GNOME Keyring GKeyFile
 * bug where `\"` causes `secret_password_lookup_sync` to return empty string.
 * Backwards-compatible with raw JSON entries on encrypted keyrings.
 */
export function wrapLibSecretPersistence<T extends PersistenceLike>(
  inner: T,
): T {
  return {
    save: (contents: string) =>
      inner.save(
        `${B64_PREFIX}${Buffer.from(contents, "utf8").toString("base64")}`,
      ),
    load: async () => {
      const raw = await inner.load();
      if (!raw) return null;
      return raw.startsWith(B64_PREFIX)
        ? Buffer.from(raw.slice(B64_PREFIX.length), "base64").toString("utf8")
        : raw;
    },
    delete: () => inner.delete(),
    reloadNecessary: (lastSync: number) => inner.reloadNecessary(lastSync),
    getFilePath: () => inner.getFilePath(),
    getLogger: () => inner.getLogger(),
    verifyPersistence: () => inner.verifyPersistence(),
    createForPersistenceValidation: () =>
      inner.createForPersistenceValidation(),
  } as T;
}
