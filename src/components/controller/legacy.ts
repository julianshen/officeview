import type { ViewerController, ViewerError, ViewerOutline } from './types'

const unsupported: ViewerError = { error: 'not-supported', message: 'the viewer controller is not available yet' }

export function createLegacyController(_bridge: unknown): ViewerController {
  return {
    outline: () => Promise.resolve({ kind: 'document', count: 0, copyAllowed: false } satisfies ViewerOutline),
    text: () => Promise.resolve(unsupported),
    search: () => Promise.resolve(unsupported),
    showMatch: () => Promise.resolve(unsupported),
    clearSearch: () => {},
    goTo: () => Promise.resolve(unsupported),
    where: () => ({ kind: 'document', page: 0, count: 0, presenting: false }),
    on: () => () => {},
  }
}
