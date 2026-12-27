// Test host for synthetic inputs. The native Excel file never enters this path.
import { OfficePackage } from '../../src/core/zip'
import { asVariant } from '../../src/testdata/macro-fixtures'
import { dispatchOnce } from '../../src/worker/vba/host'
import { CHAIN } from '../../src/worker/vba/wire'
import { parseXlsx } from '../../src/xlsx/parse'
import { WorkbookSnapshot } from '../../src/xlsx/vba/overlay'
import { probeBook, probes } from '../../scripts/vba-native-probes'

export async function prepare() {
  const bytes = await asVariant(await probeBook('worker'), 'xlsm')
  const snapshot = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(bytes)))
  return probes.map(({ id, dateExpression }, row) => {
    if (dateExpression) return { id, dateExpression }
    try {
      const plan = snapshot.reviewChain({ sheet: 0, row, col: 10 }, new Map(), [{ name: 'EchoValue', fn: true, index: 0 }])
      return { id, plan }
    } catch (err) {
      throw Error(id + ' ' + String(err))
    }
  })
}

async function mount() {
  const jobs = await prepare()
  const output = document.querySelector('output')!
  for (const [i, job] of jobs.entries()) {
    const button = document.createElement('button')
    button.textContent = job.id
    button.onclick = async event => {
      button.disabled = true
      try {
        const { plan, dateExpression } = job
        const result = await dispatchOnce(event, true, { run: i + 1, document: 1, overlay: 0 }, new AbortController().signal, w => {
          w.write(plan ? CHAIN : 1)
          w.write(0)
          if (!plan) { w.write(0); w.string('ProbeDate') }
          w.write(1)
          if (plan) {
            w.string('Function EchoValue(ByVal n As Double) As Double\nEchoValue = n\nEnd Function')
            plan.encode(w)
          } else {
            w.string('Function ProbeDate() As Date\nProbeDate = ' + dateExpression + '\nEnd Function')
            w.write(0)
          }
        })
        let value
        if (plan) {
          const { overlay } = plan.accept(result)
          value = overlay.get('0/' + i + '/9')?.value
          if (value !== overlay.get('0/' + i + '/10')?.value) throw Error('echo mismatch')
        } else {
          if (result.uint()) throw Error('unexpected messages')
          value = result.value()
          if (result.uint()) throw Error('unexpected writes')
          result.done()
        }
        if (typeof value !== 'number' || !Number.isFinite(value)) throw Error('missing numeric result')
        output.textContent = JSON.stringify({ id: job.id, value })
      } catch (err) {
        output.textContent = JSON.stringify({ id: job.id, error: String(err) })
      }
    }
    document.body.append(button)
  }
  document.body.dataset.ready = 'true'
}

if (typeof document !== 'undefined' && document.querySelector('output[data-native]'))
  void mount().catch(error => { document.body.dataset.failure = String(error) })
