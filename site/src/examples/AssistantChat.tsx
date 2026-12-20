import { useMemo, useRef } from 'react'
import { OfficeFile, type OfficeViewerHandle } from 'officeview'
import { OfficeAssistant, Pencil, type Agent, type PencilState } from '@officeview/assistant/ui'

/**
 * An assistant over a deck, driven by a fake model. The agent is a normal tool loop: it hands
 * the conversation and `tools.definitions` to the model, runs each tool call the model asks for
 * with `tools.run()`, gives the result back, and streams the model's final text. Replace
 * `fakeModel` with a call to your provider (Claude, OpenAI, a local model…) and nothing else changes.
 */
export default function AssistantChat({ url }: { url: string }) {
  const source = useMemo(() => ({ url }), [url])
  const viewer = useRef<OfficeViewerHandle>(null)
  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100%' }}>
      <p style={{ margin: 0, padding: '10px 12px', borderBottom: '1px solid #e1dfdd', font: '14px system-ui', color: '#605e5c' }}>
        Click the pencil and try: <b>what is in this deck?</b> · <b>find customers</b> · <b>read slide 2</b> ·{' '}
        <b>go to slide 3</b> · <b>present</b>, then <b>next</b> or press <b>A</b> in the show
      </p>
      {/* The floating assistant positions itself against this box. */}
      <div style={{ position: 'relative', flex: 1, minHeight: 0, display: 'flex', flexDirection: 'column' }}>
        <OfficeFile ref={viewer} data={source} style={{ flex: 1, minHeight: 0 }} />
        <OfficeAssistant viewer={viewer} agent={agent} placeholder="Ask about this deck" />
      </div>
      <PencilStates />
    </div>
  )
}

const agent: Agent = async function* ({ message, tools, signal }) {
  const transcript: Turn[] = [{ role: 'user', text: message }]
  for (let round = 0; round < 5 && !signal.aborted; round++) {
    const reply = await fakeModel(transcript)
    if (reply.type === 'tool_call') {
      const result = await tools.run(reply.name, reply.input)
      transcript.push({ role: 'tool', name: reply.name, input: reply.input, result: result as Result })
      continue
    }
    for (const word of reply.text.split(/(?<= )/)) {
      if (signal.aborted) return
      yield word
      await sleep(30)
    }
    return
  }
}

// ---- The fake model: keyword rules instead of a language model. ----

/** The fields of the tool results this fake model reads (see the tools table in the docs). */
type Result = {
  error?: string; message?: string
  count?: number; titles?: { slide: number; text: string }[]
  query?: string; total?: number; matches?: { slide?: number }[]
  text?: string; slide?: number; presenting?: boolean
}
type Turn = { role: 'user'; text: string } | { role: 'tool'; name: string; input: Record<string, unknown>; result: Result }
type ModelReply = { type: 'tool_call'; name: string; input: Record<string, unknown> } | { type: 'text'; text: string }

const HELP = 'I am a pretend model with a few rules. Try "what is in this deck?", "find customers", "read slide 2", "go to slide 3", "present", "next" or "stop".'
const call = (name: string, input: Record<string, unknown> = {}): ModelReply => ({ type: 'tool_call', name, input })
const say = (text: string): ModelReply => ({ type: 'text', text })
const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

async function fakeModel(transcript: Turn[]): Promise<ModelReply> {
  await sleep(400) // "thinking"
  const last = transcript[transcript.length - 1]
  if (last.role === 'user') return decide(last.text.trim().toLowerCase())
  // A model may chain calls: an outline without slide titles is followed by reading slide 1.
  if (last.name === 'get_outline' && !last.result.error && !last.result.titles?.length) return call('get_text', { slide: 1 })
  const before = transcript[transcript.length - 2]
  const outline = before?.role === 'tool' && before.name === 'get_outline' ? before.result : undefined
  return describe(last.name, last.input, last.result, outline)
}

/** Turns the person's message into a tool call, as a model would. */
function decide(text: string): ModelReply {
  let m: RegExpExecArray | null
  if (/what is in|what's in|outline|summar|about/.test(text)) return call('get_outline')
  if ((m = /(?:find|search(?: for)?)\s+(.+)/.exec(text))) return call('search', { query: m[1].replace(/[?.!]$/, '') })
  if ((m = /read\s+slide\s+(\d+)/.exec(text))) return call('get_text', { slide: Number(m[1]) })
  if ((m = /(?:go to|show|open)\s+slide\s+(\d+)/.exec(text))) return call('go_to', { slide: Number(m[1]) })
  if (/present|start|slideshow/.test(text)) return call('slideshow', { action: 'start' })
  if (/next/.test(text)) return call('slideshow', { action: 'next' })
  if (/previous|back/.test(text)) return call('slideshow', { action: 'previous' })
  if (/stop|exit|end/.test(text)) return call('slideshow', { action: 'exit' })
  return say(HELP)
}

/** Turns a tool result into the reply, as a model would. */
function describe(tool: string, input: Record<string, unknown>, r: Result, outline?: Result): ModelReply {
  if (r.error === 'needs-user') return say('Okay, no slideshow for now.')
  if (r.error === 'not-presenting') return say('No slideshow is running. Say "present" to start one.')
  if (r.error) return say(`That did not work: ${r.message}`)
  switch (tool) {
    case 'get_outline': {
      const titles = (r.titles ?? []).map((t) => `${t.slide}. ${t.text}`)
      return say(`This deck has ${r.count} slides: ${titles.join('; ')}.`)
    }
    case 'search':
      return r.total === 0
        ? say(`I found nothing for "${r.query}".`)
        : say(`I found ${r.total} match${r.total === 1 ? '' : 'es'} for "${r.query}", first on slide ${r.matches?.[0]?.slide}. It is highlighted in the viewer.`)
    case 'get_text':
      if (outline) return say(`This deck has ${outline.count} slides. It opens with: "${String(r.text).replace(/\s+/g, ' ').trim().slice(0, 120)}"`)
      return say(`Slide ${input.slide} says: "${String(r.text).replace(/\s+/g, ' ').trim().slice(0, 180)}"`)
    case 'go_to':
      return say('Here it is.')
    default:
      return say(r.presenting === false ? 'The slideshow has ended.' : `The slideshow is on slide ${r.slide}.`)
  }
}

// ---- The pencil on its own: every state it can show. ----

const STATES: PencilState[] = ['idle', 'listening', 'thinking', 'working', 'pointing', 'done', 'unsure']

function PencilStates() {
  return (
    <div style={{ display: 'flex', gap: 14, justifyContent: 'safe center', overflowX: 'auto', padding: '8px 12px', borderTop: '1px solid #e1dfdd', font: '12px system-ui', color: '#605e5c' }}>
      {STATES.map((state) => (
        <figure key={state} style={{ margin: 0, textAlign: 'center' }}>
          <Pencil state={state} size={48} />
          <figcaption>{state}</figcaption>
        </figure>
      ))}
    </div>
  )
}
