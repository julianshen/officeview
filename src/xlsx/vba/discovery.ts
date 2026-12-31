import type { VbaModule } from '../../core/vba/source'
import type { ProcedureChoice } from './overlay'

// Menu hints only. Never use this inventory as permission to execute.
export function discoverProcedures(project: { modules: VbaModule[] }) {
  const modules = project.modules.filter(m => m.kind === 'standard')
  const choices: ProcedureChoice[] = []
  const names = new Set<string>()
  let bytes = 0
  for (const [index, module] of modules.entries()) {
    bytes += new TextEncoder().encode(module.text).length
    const unit = module.name.toLowerCase()
    if (names.has(unit) || !/^[a-z][a-z0-9_]{0,254}$/.test(unit) || bytes > 1048576) throw new Error('Unsupported module inventory.')
    names.add(unit)
    const declarations = /^[ \t]*(?:public[ \t]+)?(sub|function)[ \t]+([a-z][a-z0-9_]{0,254})[ \t]*(?:\(([^()\r\n]*)\))?[ \t]*(?:as[ \t]+(?:integer|long|double|currency|boolean|string|variant|date)[ \t]*)?(?:'[^\r\n]*)?$/gim
    // Mask quoted defaults for discovery only. Parentheses within a string
    // do not close the parameter list. The worker still receives the original.
    const headers = module.text.replace(/"[^"\r\n]*"/g, '""')
    for (const m of headers.matchAll(declarations)) {
      const fn = m[1].toLowerCase() === 'function'
      // Formula arguments cross the worker boundary as values. Only a
      // local helper can receive a reference, including VBA's default mode.
      if (m[3]?.trim() && (!fn || m[3].split(',').some(arg => !/^[ \t]*(?:optional[ \t]+)?byval[ \t]+/i.test(arg)))) continue
      if (/^(auto_?(?:open|close|activate|deactivate|exec|exit|new)|(?:workbook|worksheet|document|presentation|application|userform)_.*)$/i.test(m[2])) continue
      if (choices.length >= 256) throw new Error('Too many procedures.')
      // Only the worker can validate the signature. The hint ensures even a
      // one-cell Range argument goes through the explicit chain review.
      const rangeArgs = m[3]?.split(',').map(arg => /\bas[ \t]+range[ \t]*$/i.test(arg))
      choices.push({ index, name: m[2], fn, rangeArgs })
    }
  }
  return { modules, choices }
}
