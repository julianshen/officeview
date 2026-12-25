import type { MacroInfo } from '../macros'
import type { OfficePackage } from '../zip'

// Deliberately outside the document/report. JSON and structured clones never
// carry a project, a package handle or a function.
export type ProjectReader = (cap: number) => Promise<Uint8Array>
const sources = new WeakMap<object, ProjectReader>()
export const projectReader = (doc: object) => sources.get(doc)

export function bindProject(doc: object, macros: MacroInfo[], source: OfficePackage | Blob) {
  const projects = macros.filter(m => m.kind === 'vba')
  if (projects.length !== 1) return
  const { part, bytes } = projects[0]
  if ('entry' in source) {
    const file = source.entry(part)
    if (file) sources.set(doc, async cap => {
      if (bytes > cap) throw new Error('Project too large')
      const { boundedBytes } = await import('../zip')
      return boundedBytes(file, cap)
    })
  } else {
    sources.set(doc, async cap => (await import('./paged')).readPagedProject(source, part, cap))
  }
}
