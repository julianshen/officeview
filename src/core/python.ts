/** The line the viewer shows for a workbook that carries Python cells. They are never run in the browser. */
export const PYTHON_NOTICE = 'This workbook contains Python. Saved results are shown.'
/** The stream manifest's notice code for a workbook whose Python cells were not run. */
export const PYTHON_NOTICE_CODE = 'python-not-run'

/** HELLO feature: the client shows Python results computed by the server, and reacts to `python-state`. */
export const PYTHON_FEATURE = 'python@1'
/** Manifest notice: a run is in progress. Saved results are shown until it ends. */
export const PYTHON_RUNNING_CODE = 'python-running'
/** Manifest notice: some cells show results computed by this server, not by Excel. */
export const PYTHON_RAN_CODE = 'python-ran'
/** Manifest notice: the run ended early or left some cells as saved, so fresh and saved results are mixed. */
export const PYTHON_PARTIAL_CODE = 'python-partial'
/**
 * The one stream message Python adds, sent once to a session that opened while a run was in progress.
 * `ready`: fresh results exist, and opening the document again shows them. `saved`: the run changed nothing, and the
 * saved results stand.
 */
export const PYTHON_STATE_MESSAGE = 'python-state'
export type PythonStateMessage = { type: typeof PYTHON_STATE_MESSAGE; state: 'ready' | 'saved' }
/** Client only, never on the wire: the run ended with fresh results, which the next open of the document shows. */
export const PYTHON_READY_CODE = 'python-ready'
/** The message key of the line a remote view shows for the manifest's Python notice, if it has one. */
export function pythonNoticeKey(notices: readonly string[]): 'stream.pythonRunning' | 'stream.pythonReady' | 'stream.pythonRan' | 'stream.pythonPartial' | 'core.python' | undefined {
  if (notices.includes(PYTHON_RUNNING_CODE)) return 'stream.pythonRunning'
  if (notices.includes(PYTHON_READY_CODE)) return 'stream.pythonReady'
  if (notices.includes(PYTHON_PARTIAL_CODE)) return 'stream.pythonPartial'
  if (notices.includes(PYTHON_RAN_CODE)) return 'stream.pythonRan'
  if (notices.includes(PYTHON_NOTICE_CODE)) return 'core.python'
  return undefined
}
