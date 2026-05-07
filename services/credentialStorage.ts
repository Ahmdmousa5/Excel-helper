export type CredentialScope = 'session' | 'persistent';

export interface CredentialStore {
  get(key: string): string;
  set(key: string, value: string, scope?: CredentialScope): void;
  remove(key: string): void;
}

const safeRead = (storage: Storage, key: string) => {
  try {
    return storage.getItem(key) || '';
  } catch {
    return '';
  }
};

const safeWrite = (storage: Storage, key: string, value: string) => {
  try {
    if (value) storage.setItem(key, value);
    else storage.removeItem(key);
  } catch {
    // Storage may be blocked in privacy modes. Callers still keep state in memory.
  }
};

class BrowserCredentialStore implements CredentialStore {
  get(key: string): string {
    if (typeof window === 'undefined') return '';
    return safeRead(window.sessionStorage, key) || safeRead(window.localStorage, key);
  }

  set(key: string, value: string, scope: CredentialScope = 'session'): void {
    if (typeof window === 'undefined') return;
    const primary = scope === 'persistent' ? window.localStorage : window.sessionStorage;
    const secondary = scope === 'persistent' ? window.sessionStorage : window.localStorage;
    safeWrite(primary, key, value);
    safeWrite(secondary, key, '');
  }

  remove(key: string): void {
    if (typeof window === 'undefined') return;
    safeWrite(window.sessionStorage, key, '');
    safeWrite(window.localStorage, key, '');
  }
}

export const credentialStore: CredentialStore = new BrowserCredentialStore();
