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
  'errors.notOpened': ({ detail }: { detail: string }) => `This file was not opened: ${detail}`,
  'errors.download': ({ status }: { status: string }) => `${status} while downloading the document`,
  'errors.compatibility': 'Large file — opened in compatibility mode',
  'errors.maybeDamaged': 'This file may be damaged; some content may be wrong',
}
