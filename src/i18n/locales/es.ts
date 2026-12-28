import type { ViewerMessages } from '../types'

const messages: ViewerMessages = {
  'core.viewer': 'Visor de documentos',
  'core.page': ({ w, h }) => `página ${w}x${h}`,
  'core.sheetLoading': 'Cargando el visor de hojas de cálculo…',
  'core.sheetFailed': 'No se pudo cargar el visor de hojas de cálculo. Vuelva a cargar la página para intentarlo de nuevo.',
  'core.macros': 'Este archivo contiene macros. No se ejecutan.',
  'core.showFailed': 'No se pudo cargar la presentación. Vuelva a cargar la página para intentarlo de nuevo.',
  'core.tooLarge': ({ name }) => `La hoja “${name}” es demasiado grande para una imagen estática.`,
  'core.tooLargeWhy': 'Esta hoja es demasiado grande para exportarla como una sola imagen.',
  'core.tooLargeFix': 'Elija un rango o imprima las páginas seleccionadas.',
  'errors.open': ({ detail }) => `No se pudo abrir este archivo. (${detail})`,
  'errors.notOffice': () => 'No se pudo abrir este archivo. Es posible que no sea un archivo de Office, que esté protegido con contraseña o que esté dañado.',
  'errors.damaged': () => 'No se pudo abrir este archivo porque está dañado o incompleto.',
  'errors.unknownFile': 'No se reconoce este archivo: no tiene contenido de Word, Excel ni PowerPoint.',
  'errors.openDocument': ({ kind }) => `Este tipo de OpenDocument (${kind}) no es compatible. Por ahora solo se pueden abrir documentos de texto (.odt).`,
  'errors.notOpened': ({ detail }) => `Este archivo no se abrió: ${detail}`,
  'errors.download': ({ status }) => `No se pudo descargar el documento (${status}).`,
  'errors.compatibility': 'Archivo grande: se abrió en modo de compatibilidad',
  'errors.maybeDamaged': 'Es posible que este archivo esté dañado; parte del contenido puede ser incorrecto',
}
export default messages
