import type { TextRef } from './types'

type Rule = [pattern: RegExp, id: string, arg?: string]

/** Errors raised in the main file, which has no room for ids. An argument is the first group, or the whole message. */
const RULES: readonly Rule[] = [
  [/central directory|^End of data reached|^Corrupted zip/, 'errors.notOffice', 'raw'],
  [/ missing — not a valid |^XML validation failed|^Unexpected XML root shape|^Invalid XML numeric character reference|corrupt deflate stream|^Bug : uncompressed data size mismatch/, 'errors.damaged', 'raw'],
  [/^Unrecognized office file: /, 'errors.unknownFile'],
  [/^Unsupported OpenDocument type '(.*)' — /, 'errors.openDocument', 'kind'],
  [/^(HTTP .*) while downloading the document$/, 'errors.download', 'status'],
]

/** The message of an error raised in the main file, found by its English wording. */
export function mainErrorText(message: string): TextRef | undefined {
  for (const [pattern, id, arg] of RULES) {
    const m = pattern.exec(message)
    if (m) return { id, args: arg ? { [arg]: m[1] ?? message } : undefined }
  }
  return undefined
}
