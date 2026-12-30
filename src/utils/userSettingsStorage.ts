/**
 * Per-user workspace preferences persisted in browser localStorage.
 * Pure TypeScript (no React imports) and safe in Node/SSR test environments.
 */

export type SavedSplitPaneSide = 'left' | 'right';

export interface UserSettings {
  rememberSplitTabLayout: boolean;
}

export const DEFAULT_USER_SETTINGS: UserSettings = {
  rememberSplitTabLayout: false,
};

export const USER_SETTINGS_STORAGE_KEY = 'tdp.userSettings.v1';
export const SPLIT_TAB_ASSIGNMENTS_STORAGE_KEY = 'tdp.splitTabAssignments.v1';

interface StorageLike {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}

function getStorage(override?: StorageLike | null): StorageLike | null {
  if (override !== undefined) return override;
  try {
    if (typeof window === 'undefined' || !window.localStorage) {
      return null;
    }
    return window.localStorage;
  } catch {
    return null;
  }
}

export function loadUserSettings(storageOverride?: StorageLike | null): UserSettings {
  const storage = getStorage(storageOverride);
  if (!storage) return { ...DEFAULT_USER_SETTINGS };

  try {
    const raw = storage.getItem(USER_SETTINGS_STORAGE_KEY);
    if (!raw) return { ...DEFAULT_USER_SETTINGS };
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') {
      return { ...DEFAULT_USER_SETTINGS };
    }
    const candidate = parsed as Partial<UserSettings>;
    return {
      ...DEFAULT_USER_SETTINGS,
      rememberSplitTabLayout:
        typeof candidate.rememberSplitTabLayout === 'boolean'
          ? candidate.rememberSplitTabLayout
          : DEFAULT_USER_SETTINGS.rememberSplitTabLayout,
    };
  } catch {
    return { ...DEFAULT_USER_SETTINGS };
  }
}

export function saveUserSettings(
  settings: UserSettings,
  storageOverride?: StorageLike | null,
): void {
  const storage = getStorage(storageOverride);
  if (!storage) return;

  try {
    storage.setItem(
      USER_SETTINGS_STORAGE_KEY,
      JSON.stringify({
        rememberSplitTabLayout: Boolean(settings.rememberSplitTabLayout),
      }),
    );
  } catch {
    // Ignore storage quota or access errors gracefully.
  }
}

export function resetUserSettings(storageOverride?: StorageLike | null): UserSettings {
  const storage = getStorage(storageOverride);
  if (storage) {
    try {
      storage.removeItem(USER_SETTINGS_STORAGE_KEY);
      storage.removeItem(SPLIT_TAB_ASSIGNMENTS_STORAGE_KEY);
    } catch {
      // Ignore storage access errors gracefully.
    }
  }
  return { ...DEFAULT_USER_SETTINGS };
}

export function loadSavedSplitAssignments(
  storageOverride?: StorageLike | null,
): Record<string, SavedSplitPaneSide> {
  const storage = getStorage(storageOverride);
  if (!storage) return {};

  try {
    const raw = storage.getItem(SPLIT_TAB_ASSIGNMENTS_STORAGE_KEY);
    if (!raw) return {};
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      return {};
    }
    const result: Record<string, SavedSplitPaneSide> = {};
    for (const [key, value] of Object.entries(parsed as Record<string, unknown>)) {
      if (value === 'left' || value === 'right') {
        result[key] = value;
      }
    }
    return result;
  } catch {
    return {};
  }
}

export function saveSavedSplitAssignments(
  assignments: Record<string, SavedSplitPaneSide>,
  storageOverride?: StorageLike | null,
): void {
  const storage = getStorage(storageOverride);
  if (!storage) return;

  try {
    storage.setItem(SPLIT_TAB_ASSIGNMENTS_STORAGE_KEY, JSON.stringify(assignments));
  } catch {
    // Ignore storage quota or access errors gracefully.
  }
}

export function clearSavedSplitAssignments(storageOverride?: StorageLike | null): void {
  const storage = getStorage(storageOverride);
  if (!storage) return;

  try {
    storage.removeItem(SPLIT_TAB_ASSIGNMENTS_STORAGE_KEY);
  } catch {
    // Ignore storage access errors gracefully.
  }
}
