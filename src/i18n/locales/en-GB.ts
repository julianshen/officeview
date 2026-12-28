import type { ViewerMessages } from '../types'

/** Only what differs from American English. */
const messages: Partial<ViewerMessages> = {
  'controls.customColor': 'Custom colour',
  'controls.customAccentColor': 'Custom accent colour',
  'sheet.canceled': 'Operation cancelled.',
  'sheet.copyCanceled': 'Copy cancelled.',
  'sheet.cfScale': ({ share }) => `Colour scale, ${share}% of range`,
}
export default messages
