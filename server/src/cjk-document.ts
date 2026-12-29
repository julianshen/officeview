/**
 * What one file says about its Chinese, Japanese and Korean text, and the scope that carries it: every layout and
 * paint of a file runs inside `inDocument`, so the contexts it uses (its own or a shared measuring one) read the
 * defaults of the file they serve, also while two files' work interleaves on one worker.
 */
import { AsyncLocalStorage } from 'node:async_hooks'
import type { CjkDefaults } from './cjk-fonts'

const scope = new AsyncLocalStorage<CjkDefaults | undefined>()

/** Runs `fn`, and everything it awaits, with a file's defaults in force; `undefined` puts none in force. */
export const inDocument = <T>(defaults: CjkDefaults | undefined, fn: () => T): T => scope.run(defaults, fn)

export const currentDefaults = (): CjkDefaults | undefined => scope.getStore()
