import type { ViewerMessages } from '../types'

const messages: ViewerMessages = {
  'core.viewer': '文档查看器',
  'core.page': ({ w, h }) => `页面 ${w}x${h}`,
  'core.sheetLoading': '正在加载电子表格查看器…',
  'core.sheetFailed': '无法加载电子表格查看器。请重新加载页面后重试。',
  'core.macros': '此文件包含宏。宏不会运行。',
  'core.showFailed': '无法加载幻灯片放映。请重新加载页面后重试。',
  'core.tooLarge': ({ name }) => `工作表“${name}”太大，无法生成静态图像。`,
  'core.tooLargeWhy': '此工作表太大，无法导出为单个图像。',
  'core.tooLargeFix': '请选择一个区域，或打印所选页面。',
  'errors.open': ({ detail }) => `无法打开此文件。（${detail}）`,
  'errors.notOffice': () => '无法打开此文件。它可能不是 Office 文件、受密码保护或已损坏。',
  'errors.damaged': () => '无法打开此文件，因为文件已损坏或不完整。',
  'errors.unknownFile': '无法识别此文件：其中没有 Word、Excel 或 PowerPoint 内容。',
  'errors.openDocument': ({ kind }) => `不支持此 OpenDocument 类型（${kind}）。目前只能打开文字处理文档 (.odt)。`,
  'errors.notOpened': ({ detail }) => `未打开此文件：${detail}`,
  'errors.download': ({ status }) => `无法下载文档（${status}）。`,
  'errors.compatibility': '文件较大，已在兼容模式下打开',
  'errors.maybeDamaged': '此文件可能已损坏，部分内容可能有误',
}
export default messages
