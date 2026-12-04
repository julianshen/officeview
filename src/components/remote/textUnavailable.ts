/** The remote views' shared notices. Their own module so the tiles-mode sheet view (and the viewer chunk it mounts)
 * never imports RemoteDocView for them (Stage 4a, F18). */
import { errorAlertCls } from '../ui/kit'

/** The parent §15 notice: with copy and text a11y both off, a remote view says this once. */
export const TEXT_UNAVAILABLE = "Text selection and search aren't available in this view."

/** §10: a session that ended (revoked, expired…). The code is on the alert's `data-stream-error` and in `onStreamNotice`. */
export const SESSION_ENDED = 'This viewing session has ended.'

/** A remote view's alert line (the present notice and the ended alert), on the surface so it reads over any backdrop. */
export const REMOTE_ALERT_CLS = `${errorAlertCls} ov:mx-3 ov:my-1 ov:bg-surface`
