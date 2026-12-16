// @vitest-environment node
import { describe, expect, it } from 'vitest'
import { renderToString } from 'react-dom/server'
import { OfficeAssistant, Pencil } from '../../src/ui/index'
import type { Agent } from '../../src/ui/index'
import { fakeViewer } from '../fake'

const agent: Agent = async () => 'hi'

describe('server rendering', () => {
  it('renders without a document', () => {
    expect(typeof document).toBe('undefined')
    expect(typeof window).toBe('undefined')
    const html = renderToString(<OfficeAssistant viewer={fakeViewer().ref} agent={agent} theme="dark" />)
    expect(html).toContain('data-ov-theme-root')
    expect(html).toContain('data-ov-theme="dark"')
    expect(html).toContain('aria-expanded="false"')
    expect(html).not.toContain('<style')
  })

  it('renders the docked panel and a bare pencil', () => {
    const html = renderToString(<OfficeAssistant viewer={{ current: null }} agent={agent} placement="docked" title="Helper" />)
    expect(html).toContain('Helper')
    expect(html).toContain('role="log"')
    expect(renderToString(<Pencil state="thinking" />)).toContain('Assistant is thinking')
  })
})
