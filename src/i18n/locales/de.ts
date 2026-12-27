import type { ViewerMessages } from '../types'

const messages: ViewerMessages = {
  'core.viewer': 'Dokumentansicht',
  'core.page': ({ w, h }) => `Seite ${w}x${h}`,
  'core.sheetLoading': 'Tabellenansicht wird geladen…',
  'core.sheetFailed': 'Die Tabellenansicht konnte nicht geladen werden. Laden Sie die Seite neu, um es erneut zu versuchen.',
  'core.macros': 'Diese Datei enthält Makros. Sie werden nicht ausgeführt.',
  'core.showFailed': 'Die Bildschirmpräsentation konnte nicht geladen werden. Laden Sie die Seite neu, um es erneut zu versuchen.',
  'core.tooLarge': ({ name }) => `Das Blatt „${name}“ ist zu groß für ein statisches Bild.`,
  'core.tooLargeWhy': 'Dieses Blatt ist zu groß, um als ein Bild exportiert zu werden.',
  'core.tooLargeFix': 'Wählen Sie einen Bereich aus, oder drucken Sie ausgewählte Seiten.',
  'errors.open': ({ detail }) => `Diese Datei konnte nicht geöffnet werden. (${detail})`,
  'errors.notOffice': () => 'Diese Datei konnte nicht geöffnet werden. Möglicherweise ist sie keine Office-Datei, kennwortgeschützt oder beschädigt.',
  'errors.damaged': () => 'Diese Datei konnte nicht geöffnet werden, weil sie beschädigt oder unvollständig ist.',
  'errors.unknownFile': 'Diese Datei wurde nicht erkannt: Sie enthält keine Word-, Excel- oder PowerPoint-Inhalte.',
  'errors.openDocument': ({ kind }) => `Dieser OpenDocument-Typ (${kind}) wird nicht unterstützt. Derzeit können nur Textdokumente (.odt) geöffnet werden.`,
  'errors.notOpened': ({ detail }) => `Diese Datei wurde nicht geöffnet: ${detail}`,
  'errors.download': ({ status }) => `Das Dokument konnte nicht heruntergeladen werden (${status}).`,
  'errors.compatibility': 'Große Datei – im Kompatibilitätsmodus geöffnet',
  'errors.maybeDamaged': 'Diese Datei ist möglicherweise beschädigt; einige Inhalte können fehlerhaft sein',
}
export default messages
