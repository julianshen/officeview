import type { ViewerMessages } from '../types'

/** Only what differs from Traditional Chinese as written in Taiwan. */
const messages: Partial<ViewerMessages> = {
  'core.tooLarge': ({ name }) => `工作表「${name}」太大，無法產生靜態圖像。`,
  'core.tooLargeWhy': '此工作表太大，無法匯出為單一圖像。',
  'sheet.pictures': ({ n }, f) => `記憶體不足，有 ${f.num(n)} 張圖像未顯示。`,
  'sheet.printPictures': ({ name, n }, f) => `記憶體不足，工作表「${name}」中有 ${f.num(n)} 張圖像未列印。`,
  'show.notesImage': '演講者備忘稿（圖像）',
}
export default messages
