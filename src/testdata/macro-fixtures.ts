/**
 * Turns a package from the OOXML builders into its macro-enabled, template or
 * show variant: the main part's content type changes, and a macro-enabled
 * variant gains a VBA project part with its content type and relationship.
 * The project bytes are a placeholder, not a compound file: nothing in the
 * viewer opens them.
 */
import JSZip from 'jszip'

export type MacroVariant = 'docm' | 'dotm' | 'dotx' | 'xlsm' | 'xltm' | 'xltx' | 'pptm' | 'potm' | 'potx' | 'ppsm' | 'ppsx'

const OOXML = 'application/vnd.openxmlformats-officedocument.'
export const MAIN_TYPES: Record<MacroVariant, string> = {
  docm: 'application/vnd.ms-word.document.macroEnabled.main+xml',
  dotm: 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
  dotx: `${OOXML}wordprocessingml.template.main+xml`,
  xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  xltm: 'application/vnd.ms-excel.template.macroEnabled.main+xml',
  xltx: `${OOXML}spreadsheetml.template.main+xml`,
  pptm: 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
  potm: 'application/vnd.ms-powerpoint.template.macroEnabled.main+xml',
  potx: `${OOXML}presentationml.template.main+xml`,
  ppsm: 'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml',
  ppsx: `${OOXML}presentationml.slideshow.main+xml`,
}
const MAIN_PART = { d: 'word/document.xml', x: 'xl/workbook.xml', p: 'ppt/presentation.xml' } as const
export const VBA_CONTENT_TYPE = 'application/vnd.ms-office.vbaProject'
export const VBA_REL_TYPE = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'
export const VBA_SIGNATURE_CONTENT_TYPE = 'application/vnd.ms-office.vbaProjectSignature'
export const VBA_SIGNATURE_REL_TYPE = 'http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature'
export const VBA_PLACEHOLDER = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3, 4])

export const hasMacros = (variant: MacroVariant): boolean => variant.endsWith('m')

export interface MacroVariantOptions {
  /** Adds a `vbaProjectSignature.bin` part beside the project. */
  signed?: boolean
  /** Extra parts, path to text or bytes (added after the variant's own). */
  parts?: Record<string, string | Uint8Array>
  /** Extra `<Override>`/`<Default>` content-type elements. */
  contentTypes?: string
  /** Extra `<Relationship>` elements for the main part. */
  mainRels?: string
}

export async function asVariant(bytes: Uint8Array, variant: MacroVariant, options: MacroVariantOptions = {}): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  const main = MAIN_PART[variant[0] as 'd' | 'x' | 'p']
  const dir = main.slice(0, main.indexOf('/'))
  const name = main.slice(dir.length + 1)
  const relsPath = `${dir}/_rels/${name}.rels`
  let ct = await zip.file('[Content_Types].xml')!.async('string')
  const override = new RegExp(`(<Override PartName="/${main}" ContentType=")[^"]*(")`)
  if (!override.test(ct)) throw new Error(`no main override for ${main}`)
  ct = ct.replace(override, `$1${MAIN_TYPES[variant]}$2`)
  let rels = zip.file(relsPath) ? await zip.file(relsPath)!.async('string')
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  let extraTypes = options.contentTypes ?? ''
  let extraRels = options.mainRels ?? ''
  if (hasMacros(variant)) {
    zip.file(`${dir}/vbaProject.bin`, VBA_PLACEHOLDER)
    extraTypes += `<Default Extension="bin" ContentType="${VBA_CONTENT_TYPE}"/>`
    extraRels += `<Relationship Id="rIdVba" Type="${VBA_REL_TYPE}" Target="vbaProject.bin"/>`
    if (options.signed) {
      zip.file(`${dir}/vbaProjectSignature.bin`, VBA_PLACEHOLDER)
      zip.file(`${dir}/_rels/vbaProject.bin.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${VBA_SIGNATURE_REL_TYPE}" Target="vbaProjectSignature.bin"/></Relationships>`)
      extraTypes += `<Override PartName="/${dir}/vbaProjectSignature.bin" ContentType="${VBA_SIGNATURE_CONTENT_TYPE}"/>`
    }
  }
  zip.file('[Content_Types].xml', ct.replace('</Types>', `${extraTypes}</Types>`))
  zip.file(relsPath, rels = rels.replace('</Relationships>', `${extraRels}</Relationships>`))
  for (const [path, data] of Object.entries(options.parts ?? {})) zip.file(path, data)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
