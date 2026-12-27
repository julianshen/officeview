import type { ViewerMessages } from '../types'

const messages: ViewerMessages = {
  'core.viewer': 'ドキュメント ビューアー',
  'core.page': ({ w, h }) => `ページ ${w}x${h}`,
  'core.sheetLoading': 'スプレッドシート ビューアーを読み込んでいます…',
  'core.sheetFailed': 'スプレッドシート ビューアーを読み込めませんでした。ページを再読み込みしてください。',
  'core.macros': 'このファイルにはマクロが含まれています。マクロは実行されません。',
  'core.showFailed': 'スライド ショーを読み込めませんでした。ページを再読み込みしてください。',
  'core.tooLarge': ({ name }) => `シート「${name}」は大きすぎるため、静止画像にできません。`,
  'core.tooLargeWhy': 'このシートは大きすぎるため、1 つの画像としてエクスポートできません。',
  'core.tooLargeFix': '範囲を選択するか、選択したページを印刷してください。',
  'errors.open': ({ detail }) => `このファイルを開けませんでした。（${detail}）`,
  'errors.notOffice': () => 'このファイルを開けませんでした。Office ファイルではないか、パスワードで保護されているか、破損している可能性があります。',
  'errors.damaged': () => 'ファイルが破損しているか不完全なため、開けませんでした。',
  'errors.unknownFile': 'このファイルを認識できませんでした。Word、Excel、PowerPoint の内容が見つかりません。',
  'errors.openDocument': ({ kind }) => `この種類の OpenDocument（${kind}）には対応していません。現在開けるのはワープロ文書 (.odt) のみです。`,
  'errors.notOpened': ({ detail }) => `このファイルは開かれませんでした: ${detail}`,
  'errors.download': ({ status }) => `ドキュメントをダウンロードできませんでした（${status}）。`,
  'errors.compatibility': 'サイズの大きいファイルのため、互換モードで開きました',
  'errors.maybeDamaged': 'このファイルは破損している可能性があり、一部の内容が正しくない場合があります',
}
export default messages
