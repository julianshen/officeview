import type { ViewerMessages } from '../types'

const messages: ViewerMessages = {
  'core.viewer': '문서 뷰어',
  'core.page': ({ w, h }) => `페이지 ${w}x${h}`,
  'core.sheetLoading': '스프레드시트 뷰어를 로드하는 중…',
  'core.sheetFailed': '스프레드시트 뷰어를 로드할 수 없습니다. 페이지를 새로 고친 후 다시 시도하세요.',
  'core.macros': '이 파일에는 매크로가 포함되어 있습니다. 매크로는 실행되지 않습니다.',
  'core.showFailed': '슬라이드 쇼를 로드할 수 없습니다. 페이지를 새로 고친 후 다시 시도하세요.',
  'core.tooLarge': ({ name }) => `"${name}" 시트가 너무 커서 정적 이미지로 만들 수 없습니다.`,
  'core.tooLargeWhy': '이 시트는 너무 커서 하나의 이미지로 내보낼 수 없습니다.',
  'core.tooLargeFix': '범위를 선택하거나 선택한 페이지를 인쇄하세요.',
  'errors.open': ({ detail }) => `이 파일을 열 수 없습니다. (${detail})`,
  'errors.notOffice': () => '이 파일을 열 수 없습니다. Office 파일이 아니거나, 암호로 보호되어 있거나, 손상되었을 수 있습니다.',
  'errors.damaged': () => '파일이 손상되었거나 불완전하여 열 수 없습니다.',
  'errors.unknownFile': '이 파일을 인식할 수 없습니다. Word, Excel 또는 PowerPoint 콘텐츠가 없습니다.',
  'errors.openDocument': ({ kind }) => `이 OpenDocument 형식(${kind})은 지원되지 않습니다. 현재는 워드 프로세싱 문서(.odt)만 열 수 있습니다.`,
  'errors.notOpened': ({ detail }) => `이 파일을 열지 않았습니다. ${detail}`,
  'errors.download': ({ status }) => `문서를 다운로드할 수 없습니다(${status}).`,
  'errors.compatibility': '큰 파일이므로 호환 모드로 열었습니다',
  'errors.maybeDamaged': '이 파일은 손상되었을 수 있으며 일부 내용이 잘못되었을 수 있습니다',
}
export default messages
