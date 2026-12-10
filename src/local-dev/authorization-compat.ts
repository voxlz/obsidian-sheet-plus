import { check, update } from '@ljcoder/authorization'

/**
 * Local-development compatibility layer for `@ljcoder/authorization`.
 *
 * This repository is normally a submodule of the author's private monorepo and
 * expects an unpublished build of the package. The version on npm (1.10.3) only
 * exposes `check` and `update`, so the newer symbols this source tree imports are
 * provided here instead. Delete this file and point the imports back at
 * `@ljcoder/authorization` once the monorepo or a newer release is available.
 */

export { check, update }

/** Storage adapter used to move license data out of the vault into app-level storage. */
export interface AuthorizationStorage {
  getItem: (key: string) => string | null
  setItem: (key: string, value: string) => void
  removeItem: (key: string) => void
}

export interface LicenseDeviceInfo {
  deviceId: string
  deviceName?: string
  deviceModel?: string
  /** True for the machine currently in use; such entries cannot be removed. */
  current?: boolean
  /** Unix timestamp in seconds. */
  lastSeenAt: number
}

export interface LicenseDeviceListResult {
  ok: boolean
  devices: LicenseDeviceInfo[]
}

export interface LicenseDeviceRemoveResult {
  ok: boolean
}

let storage: AuthorizationStorage | null = null

/**
 * The published package reads `localStorage` directly, so it cannot be redirected.
 * The adapter is still recorded (and used by `migrateLegacyStorage` in the caller)
 * to keep the call signature identical to the upstream implementation.
 */
export function configureAuthorizationStorage(adapter: AuthorizationStorage): void {
  storage = adapter
}

export function getAuthorizationStorage(): AuthorizationStorage | null {
  return storage
}

/**
 * Extract a replacement license code from an `update()` response payload.
 * The payload is untyped here, so common key names are probed and numeric
 * status fields (such as `code: 200`) are skipped.
 */
export function getIssuedLicenseCode(data: unknown): string | null {
  if (typeof data === 'string') {
    return data.trim() || null
  }

  if (!data || typeof data !== 'object') {
    return null
  }

  const record = data as Record<string, unknown>

  for (const key of ['issuedLicenseCode', 'licenseCode', 'authorizationCode']) {
    const value = record[key]
    if (typeof value === 'string' && value.trim()) {
      return value.trim()
    }
  }

  for (const key of ['data', 'payload', 'result']) {
    const nested = getIssuedLicenseCode(record[key])
    if (nested) {
      return nested
    }
  }

  return null
}

/**
 * The device endpoints live in the private license backend, which is not
 * reachable from a standalone clone. Reporting failure keeps the settings UI
 * honest instead of showing an empty device list that looks authoritative.
 */
export async function getLicenseDevices(_code: string): Promise<LicenseDeviceListResult> {
  return { ok: false, devices: [] }
}

export async function removeLicenseDevice(_code: string, _deviceId: string): Promise<LicenseDeviceRemoveResult> {
  return { ok: false }
}
