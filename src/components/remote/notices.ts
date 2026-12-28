/** What the remote views' notices share. Its own module so the tiles-mode sheet view (and the viewer chunk it mounts)
 * never imports RemoteDocView for it (Stage 4a, F18). */
import { controls } from '../../i18n/en/controls'
import { stream } from '../../i18n/en/stream'
import type { T } from '../../i18n/types'
import { errorAlertCls } from '../ui/kit'

/** The remote views' messages. */
export const WORDS = { ...controls, ...stream }
/** A message kept while it shows, and worded as it renders: a language change rewords it. */
export type Line = (t: T<typeof WORDS>) => string

/** A remote view's alert line (the present notice and the ended alert), on the surface so it reads over any backdrop. */
export const REMOTE_ALERT_CLS = `${errorAlertCls} ov:mx-3 ov:my-1 ov:bg-surface`
