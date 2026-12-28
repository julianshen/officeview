/**
 * English for file errors and load notices. An argument named `raw` is the whole English sentence the reader sees
 * today; other languages leave it out.
 */
export const errors = {
  'errors.open': ({ detail }: { detail: string }) => detail,
  'errors.notOffice': ({ raw }: { raw: string }) => raw,
  'errors.damaged': ({ raw }: { raw: string }) => raw,
  'errors.unknownFile': 'Unrecognized office file: no word/xl/ppt content detected',
  'errors.openDocument': ({ kind }: { kind: string }) => `Unsupported OpenDocument type '${kind}' — only word-processing (.odt) documents render for now`,
  'errors.tooLarge': ({ raw }: { raw: string }) => raw,
  'errors.needsStorage': ({ raw }: { raw: string }) => raw,
  'errors.storageFull': ({ raw }: { raw: string }) => raw,
  'errors.sessionEnded': ({ raw }: { raw: string }) => raw,
  'errors.connectFailed': ({ raw }: { raw: string }) => raw,
  'errors.accessRefused': ({ raw }: { raw: string }) => raw,
  'errors.serverBusy': ({ raw }: { raw: string }) => raw,
  'errors.streamFormat': ({ raw }: { raw: string }) => raw,
  'errors.download': ({ status }: { status: string }) => `${status} while downloading the document`,
  'errors.compatibility': 'Large file — opened in compatibility mode',
  'errors.maybeDamaged': 'This file may be damaged; some content may be wrong',
  'errors.savedValues': ({ n }: { n: number }) => `Showing saved values — ${n} formulas not recalculated (file too large)`,
  'errors.savedValuesLimit': ({ n }: { n: number }) => `Showing saved values — ${n} formulas not recalculated (formula evaluation limit)`,
  'errors.alternateContent': ({ part }: { part: string }) => `Some cell data in ${part} is wrapped in mc:AlternateContent and is not shown`,
}
