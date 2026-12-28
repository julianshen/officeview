import type { PackageErrorCode } from '../core/package-error'
import type { StreamErrorCode } from '../stream/remote/errors'
import type { errors } from './en/errors'
import type { TextRef } from './types'

type Id = keyof typeof errors

/** Null: the code covers too much to say one thing, so the wording decides. */
const PACKAGE: Record<PackageErrorCode, Id | null> = {
  'resource-limit': 'errors.tooLarge',
  'storage-error': 'errors.needsStorage',
  quota: 'errors.storageFull',
  // A file that is not an Office file, a damaged one, or any failure met while reading a large spreadsheet.
  'parse-error': null,
  unsupported: null,
  cancelled: null,
}
/** The codes that can end the opening of a stream. */
const STREAM: Partial<Record<StreamErrorCode, Id>> = {
  'session-expired': 'errors.sessionEnded',
  revoked: 'errors.sessionEnded',
  superseded: 'errors.sessionEnded',
  closed: 'errors.sessionEnded',
  'session-rotated': 'errors.sessionEnded',
  'connect-failed': 'errors.connectFailed',
  'ready-timeout': 'errors.connectFailed',
  'auth-failed': 'errors.accessRefused',
  'policy-refused': 'errors.accessRefused',
  'rate-limited': 'errors.serverBusy',
  'unsupported-format': 'errors.streamFormat',
}
const CODES = new Map<unknown, Partial<Record<string, Id | null>>>([['ImportRefusal', PACKAGE], ['PackageError', PACKAGE], ['StreamSessionError', STREAM]])

/**
 * The message of one of our own errors, found by its code. A host's error may use the same codes, so the name counts
 * too. `raw` is the English of the error, which a host may have rejected with something other than text in it.
 */
export function codeText(e: unknown, raw: string): TextRef | undefined {
  const { name, code } = (e ?? {}) as { name?: unknown; code?: string }
  const id = code && CODES.get(name)?.[code]
  return id ? { id, args: { raw } } : undefined
}
