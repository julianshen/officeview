import type { ViewerMessages } from '../types'

const messages: ViewerMessages = {
  'core.viewer': '文件檢視器',
  'core.page': ({ w, h }) => `頁面 ${w}x${h}`,
  'core.sheetLoading': '正在載入試算表檢視器…',
  'core.sheetFailed': '無法載入試算表檢視器。請重新載入頁面後再試一次。',
  'core.macros': '此檔案包含巨集。巨集不會執行。',
  'core.showFailed': '無法載入投影片放映。請重新載入頁面後再試一次。',
  'core.tooLarge': ({ name }) => `工作表「${name}」太大，無法產生靜態影像。`,
  'core.tooLargeWhy': '此工作表太大，無法匯出為單一影像。',
  'core.tooLargeFix': '請選擇範圍，或列印選取的頁面。',
  'errors.open': ({ detail }) => `無法開啟此檔案。（${detail}）`,
  'errors.notOffice': () => '無法開啟此檔案。它可能不是 Office 檔案、受密碼保護或已損毀。',
  'errors.damaged': () => '無法開啟此檔案，因為檔案已損毀或不完整。',
  'errors.unknownFile': '無法辨識此檔案：其中沒有 Word、Excel 或 PowerPoint 內容。',
  'errors.openDocument': ({ kind }) => `不支援此 OpenDocument 類型（${kind}）。目前只能開啟文字處理文件 (.odt)。`,
  'errors.notOpened': ({ detail }) => `未開啟此檔案：${detail}`,
  'errors.download': ({ status }) => `無法下載文件（${status}）。`,
  'errors.compatibility': '檔案較大，已在相容模式下開啟',
  'errors.maybeDamaged': '此檔案可能已損毀，部分內容可能有誤',
}
export default messages
